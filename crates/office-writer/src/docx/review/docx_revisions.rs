//! Save native Word run revisions, tracking and review protection.

use std::collections::{HashMap, HashSet};
use std::fmt::Write as _;

use serde::Deserialize;
use serde_json::Value;

use super::{
    ExportError, WriteContext, body_marker_revisions, deleted_note_revisions, get,
    note_move_revisions, note_revisions, paragraph_format_revisions, paragraph_revisions,
    table_format_revisions, table_row_revisions, xml_attribute,
};

const MAX_REVISIONS: usize = 20_000;
const MAX_DELETED_UNITS: usize = 2_000_000;

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct State {
    version: u8,
    tracking: bool,
    changes: Vec<Revision>,
    #[serde(default)]
    paragraphs: Vec<paragraph_revisions::ParagraphRevision>,
    #[serde(default)]
    paragraph_formats: Vec<paragraph_format_revisions::Revision>,
    #[serde(default)]
    table_rows: Vec<table_row_revisions::Revision>,
    #[serde(default)]
    table_deletions: Vec<table_row_revisions::WholeDeletion>,
    #[serde(default)]
    table_formats: Vec<table_format_revisions::Revision>,
    #[serde(default)]
    notes: Vec<note_revisions::NoteInsertion>,
    #[serde(default)]
    note_deletions: Vec<deleted_note_revisions::Deletion>,
    #[serde(default)]
    note_moves: Vec<note_move_revisions::Movement>,
    #[serde(default)]
    body_markers: Vec<body_marker_revisions::Revision>,
    unresolved: Vec<serde::de::IgnoredAny>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
pub(super) struct Revision {
    id: String,
    pub(super) block_id: String,
    author: String,
    source_author_id: Option<String>,
    date: Option<String>,
    start_offset: usize,
    end_offset: usize,
    start_note_reference_count: Option<usize>,
    end_note_reference_count: Option<usize>,
    start_body_marker_count: Option<usize>,
    end_body_marker_count: Option<usize>,
    kind: Kind,
    runs: Option<Vec<Value>>,
}

impl Revision {
    pub(super) fn excludes_archived_objects(&self, positions: &[usize]) -> bool {
        let first = positions.partition_point(|offset| *offset < self.start_offset);
        positions.get(first).is_none_or(|offset| *offset >= self.end_offset)
    }
}

#[derive(Clone, Copy, Deserialize, PartialEq, Eq)]
#[serde(rename_all = "camelCase")]
pub(super) enum Kind {
    Insertion,
    Deletion,
}

#[derive(Default)]
pub(super) struct Plan {
    tracking: bool,
    protection: String,
    pub(super) paragraphs: paragraph_revisions::Plan,
    pub(super) paragraph_formats: paragraph_format_revisions::Plan,
    pub(super) table_rows: table_row_revisions::Plan,
    pub(super) table_formats: table_format_revisions::Plan,
    pub(super) notes: note_revisions::Plan,
    pub(super) deleted_notes: deleted_note_revisions::Plan,
    pub(super) note_moves: note_move_revisions::Plan,
    pub(super) body_markers: body_marker_revisions::Plan,
    by_block: HashMap<String, Vec<(u32, Revision)>>,
}

impl Plan {
    pub(super) fn from_model(model: &Value) -> Result<Self, ExportError> {
        let metadata = get(model, "metadata");
        let mut plan = Self {
            protection: protection_settings(get(metadata, "documentReviewProtection"))?,
            ..Self::default()
        };
        let state = get(metadata, "documentRevisions");
        if state.is_null() {
            return Ok(plan);
        }
        let mut state = State::deserialize(state)
            .map_err(|error| ExportError::invalid(format!("DOCX_REVISION_INVALID: {error}")))?;
        if state.version != 1
            || state.changes.len()
                + state.paragraphs.len()
                + state
                    .paragraphs
                    .iter()
                    .map(|change| change.children.len())
                    .sum::<usize>()
                + state.paragraph_formats.len()
                + state.table_rows.len()
                + state
                    .table_rows
                    .iter()
                    .map(|change| change.children.len() + change.paragraph_formats.len())
                    .sum::<usize>()
                + state.table_formats.len()
                + state
                    .table_deletions
                    .iter()
                    .map(|change| {
                        change.rows.len() + change.changes.len() + change.paragraph_formats.len()
                    })
                    .sum::<usize>()
                + state.notes.len()
                + state.note_deletions.len()
                + state.note_moves.len()
                + state.body_markers.len()
                > MAX_REVISIONS
        {
            return Err(ExportError::invalid(
                "DOCX_REVISION_INVALID: version or budget",
            ));
        }
        if !state.unresolved.is_empty() {
            return Err(ExportError::invalid(
                "DOCX_REVISION_UNRESOLVED: download would discard unsupported native tracked changes",
            ));
        }
        plan.tracking = state.tracking;
        let mut ids = HashSet::new();
        let mut units = 0;
        let mut live_inline = HashSet::new();
        if !state.paragraphs.is_empty() {
            live_inline.extend(state.changes.iter().map(|change| change.block_id.clone()));
        }
        for change in &mut state.paragraphs {
            state.changes.extend(change.take_children()?);
        }
        for change in &mut state.table_rows {
            change.take_children(&mut state.changes, &mut state.paragraph_formats)?;
        }
        for change in &mut state.table_deletions {
            change.take_nested(&mut state.changes, &mut state.paragraph_formats)?;
        }
        let inline_count = state.changes.len() as u32;
        let note_start = inline_count + state.paragraphs.len() as u32 * 2 + 1;
        let marker_start = note_start + state.notes.len() as u32;
        let deleted_note_start = marker_start + state.body_markers.len() as u32;
        let movement_start = deleted_note_start + state.note_deletions.len() as u32;
        let format_start = movement_start + state.note_moves.len() as u32 * 4;
        let table_row_start = format_start + state.paragraph_formats.len() as u32;
        let table_format_start = table_row_start + state.table_rows.len() as u32;
        let mut whole_start = table_format_start + state.table_formats.len() as u32;
        for (index, change) in state.changes.into_iter().enumerate() {
            if change.id.is_empty()
                || change.block_id.is_empty()
                || !ids.insert(change.id.clone())
                || change.author.len() > 1024
                || change.author.chars().any(char::is_control)
                || !valid_source_author(change.source_author_id.as_deref())
                || change
                    .date
                    .as_deref()
                    .is_some_and(|value| value.len() > 64 || value.chars().any(char::is_control))
            {
                return Err(ExportError::invalid(
                    "DOCX_REVISION_INVALID: revision identity or author",
                ));
            }
            match change.kind {
                Kind::Insertion
                    if change.start_offset < change.end_offset && change.runs.is_none() => {}
                Kind::Deletion if change.start_offset == change.end_offset => {
                    let Some(runs) = change.runs.as_ref().filter(|runs| !runs.is_empty()) else {
                        return Err(ExportError::invalid(
                            "DOCX_REVISION_INVALID: missing deleted runs",
                        ));
                    };
                    let start_units = units;
                    for run in runs {
                        let Some(text) = deleted_text(run) else {
                            return Err(ExportError::invalid(
                                "DOCX_REVISION_INVALID: deleted text includes an unsupported object",
                            ));
                        };
                        units += text.encode_utf16().count();
                        if units > MAX_DELETED_UNITS {
                            return Err(ExportError::invalid(
                                "DOCX_REVISION_INVALID: deleted text exceeds budget",
                            ));
                        }
                    }
                    if units == start_units {
                        return Err(ExportError::invalid(
                            "DOCX_REVISION_INVALID: empty deleted text",
                        ));
                    }
                }
                _ => {
                    return Err(ExportError::invalid(
                        "DOCX_REVISION_INVALID: unexpected range or deleted runs",
                    ));
                }
            }
            // IDs are unique even when different source parts shared a Word ID.
            plan.by_block
                .entry(change.block_id.clone())
                .or_default()
                .push((index as u32 + 1, change));
        }
        for (index, change) in state.paragraphs.into_iter().enumerate() {
            if change.id.is_empty()
                || !ids.insert(change.id.clone())
                || change.author.len() > 1024
                || change.author.chars().any(char::is_control)
                || !valid_source_author(change.source_author_id.as_deref())
                || change
                    .date
                    .as_deref()
                    .is_some_and(|date| date.len() > 64 || date.chars().any(char::is_control))
            {
                return Err(ExportError::invalid(
                    "DOCX_PARAGRAPH_REVISION: invalid revision identity or author",
                ));
            }
            let id =
                plan.paragraphs
                    .add(change, inline_count + index as u32 * 2 + 1, &mut units)?;
            if units > MAX_DELETED_UNITS
                || live_inline.contains(&id) && plan.paragraphs.is_deleted(&id)
            {
                return Err(ExportError::invalid(
                    "DOCX_PARAGRAPH_REVISION: budget or live inline revision in a removed paragraph",
                ));
            }
        }
        for (index, change) in state.notes.into_iter().enumerate() {
            if change.id.is_empty() || !ids.insert(change.id.clone()) {
                return Err(ExportError::invalid(
                    "DOCX_NOTE_REVISION: duplicated revision identity",
                ));
            }
            plan.notes.add(change, note_start + index as u32)?;
        }
        for (index, change) in state.body_markers.into_iter().enumerate() {
            if change.id.is_empty() || !ids.insert(change.id.clone()) {
                return Err(ExportError::invalid(
                    "DOCX_BODY_MARKER_REVISION: duplicated revision identity",
                ));
            }
            plan.body_markers.add(change, marker_start + index as u32)?;
        }
        for (index, change) in state.note_deletions.into_iter().enumerate() {
            if change.id.is_empty() || !ids.insert(change.id.clone()) {
                return Err(ExportError::invalid(
                    "DOCX_NOTE_REVISION: duplicated revision identity",
                ));
            }
            plan.deleted_notes
                .add(change, deleted_note_start + index as u32)?;
        }
        for (index, movement) in state.note_moves.into_iter().enumerate() {
            if movement.id.is_empty()
                || !ids.insert(movement.id.clone())
                || plan.notes.contains_reference(&movement.reference_run_id)
            {
                return Err(ExportError::invalid(
                    "DOCX_NOTE_MOVE: duplicated movement identity",
                ));
            }
            plan.note_moves
                .add(movement_start + index as u32 * 4, movement)?;
        }
        for (index, change) in state.paragraph_formats.into_iter().enumerate() {
            if change.id.is_empty() || !ids.insert(change.id.clone()) {
                return Err(ExportError::invalid(
                    "DOCX_PARAGRAPH_FORMAT_REVISION: duplicate identity",
                ));
            }
            units += plan
                .paragraph_formats
                .add(format_start + index as u32, change)?;
            if units > MAX_DELETED_UNITS {
                return Err(ExportError::invalid(
                    "DOCX_PARAGRAPH_FORMAT_REVISION: retained property budget",
                ));
            }
        }
        for (index, change) in state.table_rows.into_iter().enumerate() {
            if change.id.is_empty() || !ids.insert(change.id.clone()) {
                return Err(ExportError::invalid(
                    "DOCX_TABLE_ROW_REVISION: duplicate identity",
                ));
            }
            units += plan
                .table_rows
                .add(table_row_start + index as u32, change)?;
            if units > MAX_DELETED_UNITS {
                return Err(ExportError::invalid(
                    "DOCX_TABLE_ROW_REVISION: archived row budget",
                ));
            }
        }
        for (index, change) in state.table_formats.into_iter().enumerate() {
            if change.id.is_empty() || !ids.insert(change.id.clone()) {
                return Err(ExportError::invalid(
                    "DOCX_TABLE_FORMAT_REVISION: duplicate identity",
                ));
            }
            units += plan
                .table_formats
                .add(table_format_start + index as u32, change)?;
            if units > MAX_DELETED_UNITS {
                return Err(ExportError::invalid(
                    "DOCX_TABLE_FORMAT_REVISION: previous property budget",
                ));
            }
        }
        for change in state.table_deletions {
            if change.id.is_empty() || !ids.insert(change.id.clone()) {
                return Err(ExportError::invalid(
                    "DOCX_TABLE_ROW_REVISION: duplicate identity",
                ));
            }
            let count = change.rows.len() as u32;
            units += plan.table_rows.add_whole(whole_start, change)?;
            whole_start += count;
            if units > MAX_DELETED_UNITS {
                return Err(ExportError::invalid(
                    "DOCX_TABLE_ROW_REVISION: archived table budget",
                ));
            }
        }
        Ok(plan)
    }

    pub(super) fn needs_block(&self, block_id: &str) -> bool {
        self.by_block.contains_key(block_id)
            || self.paragraph_formats.needs_block(block_id)
            || self.table_rows.needs_table(block_id)
            || self.table_formats.needs_table(block_id)
    }

    pub(super) fn tracking_settings(&self) -> &'static str {
        if self.tracking {
            "<w:trackRevisions/>"
        } else {
            ""
        }
    }

    pub(super) fn protection_settings(&self) -> &str {
        &self.protection
    }

    pub(super) fn assert_consumed(&self) -> Result<(), ExportError> {
        if self.by_block.is_empty()
            && self.paragraphs.is_consumed()
            && self.paragraph_formats.is_consumed()
            && self.table_rows.is_consumed()
            && self.table_formats.is_consumed()
            && self.notes.is_consumed()
            && self.deleted_notes.is_consumed()
            && self.note_moves.is_consumed()
            && self.body_markers.is_consumed()
        {
            Ok(())
        } else {
            Err(ExportError::invalid(
                "DOCX_REVISION_UNWRITTEN: no native paragraph for a pending tracked change",
            ))
        }
    }
}

pub(super) fn valid_source_author(id: Option<&str>) -> bool {
    id.is_none_or(|id| {
        !id.trim().is_empty() && id.len() <= 1024 && !id.chars().any(char::is_control)
    })
}

pub(super) fn source_author_attribute(id: Option<&str>) -> String {
    id.map_or_else(String::new, |id| {
        format!(r#" oouserid="{}""#, xml_attribute(id))
    })
}

// ONLYOFFICE core 17bd0351: DocxFormat/Settings/Settings.cpp, CDocProtect.
// Render allowlisted attributes instead of copying arbitrary XML into settings.
fn protection_settings(value: &Value) -> Result<String, ExportError> {
    if value.is_null() {
        return Ok(String::new());
    }
    let attributes = value.as_object().ok_or_else(|| {
        ExportError::invalid("DOCX_REVIEW_PROTECTION: settings must be an object")
    })?;
    let mut xml = String::from("<w:documentProtection");
    for (name, value) in attributes {
        let valid_name = matches!(
            name.as_str(),
            "edit"
                | "enforcement"
                | "formatting"
                | "algorithmName"
                | "hashValue"
                | "saltValue"
                | "spinCount"
                | "cryptProviderType"
                | "cryptAlgorithmClass"
                | "cryptAlgorithmType"
                | "cryptAlgorithmSid"
                | "cryptSpinCount"
                | "cryptProvider"
                | "algIdExt"
                | "algIdEx"
                | "algIdExtSource"
                | "cryptProviderTypeExt"
                | "cryptProviderTypeExtSource"
                | "hash"
                | "salt"
        );
        let Some(value) = value.as_str().filter(|value| {
            value.len() <= 4096
                && valid_name
                && !value
                    .chars()
                    .any(|ch| ch.is_control() && !matches!(ch, '\t' | '\n' | '\r'))
                && (!matches!(name.as_str(), "enforcement" | "formatting")
                    || matches!(*value, "false" | "0" | "off" | "true" | "1" | "on"))
        }) else {
            return Err(ExportError::invalid(
                "DOCX_REVIEW_PROTECTION: invalid setting attribute",
            ));
        };
        write!(xml, " w:{name}=\"{}\"", xml_attribute(value))
            .expect("writing to a String cannot fail");
    }
    xml.push_str("/>");
    Ok(xml)
}

pub(super) fn deleted_text(run: &Value) -> Option<&str> {
    let meta = get(run, "metadata");
    let disallowed = [
        "note",
        "noteReference",
        "noteBodyMarker",
        "latexFormula",
        "shapeAtom",
        "chartAtom",
        "imageAtom",
    ];
    if disallowed.iter().any(|key| !get(meta, key).is_null())
        || !get(run, "footnoteId").is_null()
        || !get(run, "endnoteId").is_null()
    {
        return None;
    }
    get(run, "text")
        .as_str()
        .filter(|text| !text.contains(['\u{fffc}', '\r', '\u{2029}']))
}

pub(super) struct Boundary {
    pub offset: usize,
    pub note_reference_count: Option<usize>,
    pub body_marker_count: Option<usize>,
    pub priority: u8,
    pub order: i64,
    pub xml: String,
    pub insertion_range: Option<((usize, Option<usize>), (usize, Option<usize>))>,
    pub insertion_body_counts: Option<(usize, usize)>,
}

pub(super) fn boundaries(
    context: &mut WriteContext<'_>,
    block_id: &str,
    prefix: usize,
    total: usize,
    endpoint: impl Fn(usize) -> bool,
) -> Result<Vec<Boundary>, ExportError> {
    let Some(mut changes) = context.revisions.by_block.remove(block_id) else {
        return Ok(Vec::new());
    };
    changes.sort_by_key(|(_, change)| {
        (
            change.start_offset,
            change.start_note_reference_count.unwrap_or(0),
            change.start_body_marker_count.unwrap_or(0),
            change.kind == Kind::Insertion,
        )
    });
    let mut events = Vec::new();
    let mut previous_end = prefix;
    for (id, change) in changes {
        let start = change.start_offset;
        let end = change.end_offset;
        if change.start_body_marker_count.is_some() != change.end_body_marker_count.is_some()
            || change
                .start_body_marker_count
                .zip(change.end_body_marker_count)
                .is_some_and(|(a, b)| a != b)
        {
            return Err(ExportError::invalid(
                "DOCX_REVISION_BOUNDARY: text revision cannot own an independent body marker",
            ));
        }
        if start < previous_end || end > total || !endpoint(start) || !endpoint(end) {
            return Err(ExportError::invalid(
                "DOCX_REVISION_BOUNDARY: tracked range overlaps unsupported markup or an invalid UTF-16 boundary",
            ));
        }
        let tag = if change.kind == Kind::Insertion {
            "ins"
        } else {
            "del"
        };
        let date = change
            .date
            .as_deref()
            .filter(|date| !date.is_empty())
            .map_or_else(String::new, |date| {
                format!(" w:date=\"{}\"", xml_attribute(date))
            });
        let source_author = source_author_attribute(change.source_author_id.as_deref());
        let begin = format!(
            "<w:{tag} w:id=\"{id}\" w:author=\"{}\"{date}{source_author}>",
            xml_attribute(&change.author),
        );
        let close = format!("</w:{tag}>");
        match (change.kind, change.runs) {
            (Kind::Insertion, None) => {
                let insertion_range = Some((
                    (start, change.start_note_reference_count),
                    (end, change.end_note_reference_count),
                ));
                events.push(Boundary {
                    offset: start,
                    note_reference_count: change.start_note_reference_count,
                    body_marker_count: change.start_body_marker_count,
                    priority: 6,
                    order: i64::from(id),
                    xml: begin,
                    insertion_range,
                    insertion_body_counts: change
                        .start_body_marker_count
                        .zip(change.end_body_marker_count),
                });
                events.push(Boundary {
                    offset: end,
                    note_reference_count: change.end_note_reference_count,
                    body_marker_count: change.end_body_marker_count,
                    priority: 0,
                    order: i64::MIN,
                    xml: close,
                    insertion_range,
                    insertion_body_counts: change
                        .start_body_marker_count
                        .zip(change.end_body_marker_count),
                });
                previous_end = end;
            }
            (Kind::Deletion, Some(runs)) => {
                if change.start_note_reference_count != change.end_note_reference_count {
                    return Err(ExportError::invalid(
                        "DOCX_REVISION_BOUNDARY: deleted text must occupy one reference boundary",
                    ));
                }
                let removed = context
                    .runs(&runs)?
                    .replace("<w:t ", "<w:delText ")
                    .replace("</w:t>", "</w:delText>");
                events.push(Boundary {
                    offset: start,
                    note_reference_count: change.start_note_reference_count,
                    body_marker_count: change.start_body_marker_count,
                    priority: 4,
                    order: i64::from(id),
                    xml: format!("{begin}{removed}{close}"),
                    insertion_range: None,
                    insertion_body_counts: None,
                });
            }
            _ => {
                return Err(ExportError::invalid(
                    "DOCX_REVISION_INVALID: inconsistent revision plan",
                ));
            }
        }
    }
    Ok(events)
}
