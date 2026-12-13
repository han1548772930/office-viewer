//! Native note body marks share paragraph events with references and revisions.
use std::collections::{HashMap, HashSet};

use serde_json::Value;

use super::super::{NoteKind, WriteContext, get, slice_utf16, text_fields};
use super::{NotePositions, marker_writer, optional_reference_count};
use crate::ExportError;

pub(in super::super) struct BodyMarkerEvent {
    pub offset: usize,
    pub rank: usize,
    pub xml: String,
    pub deleted_order: Option<usize>,
}

fn invalid(message: &str) -> ExportError {
    ExportError::invalid(format!("DOCX_NOTE_BODY_MARKER_INVALID: {message}"))
}

/// Register an entire note before any paragraph is written, including tables.
/// An explicit collection suppresses the legacy first-paragraph decoration.
pub(super) fn prepare(
    context: &mut WriteContext<'_>,
    value: &Value,
    kind: NoteKind,
    blocks: &[Value],
) -> Result<bool, ExportError> {
    if !context.note_body_markers.is_empty() {
        return Err(invalid("previous note has unwritten paragraph markers"));
    }
    let expected_kind = if kind == NoteKind::Footnote {
        "footnote"
    } else {
        "endnote"
    };
    let mut plan = HashMap::new();
    let note_id = get(value, "id")
        .as_str()
        .ok_or_else(|| invalid("note identity is missing"))?;
    let mut ids = HashSet::new();
    let layout = get(
        get(get(value, "metadata"), "officeNoteSource"),
        "bodyMarkerLayout",
    );
    for paragraph in text_fields::note_marker_paragraphs(blocks)? {
        let empty = serde_json::json!({ "version": 1, "kind": expected_kind, "markers": [] });
        let stored = get(paragraph.block, "metadata").get("officeNoteBodyMarkers");
        let deletions =
            context
                .revisions
                .body_markers
                .take_deletions(kind, note_id, &paragraph.id)?;
        if stored.is_none() && deletions.is_empty() {
            continue;
        }
        let collection = stored.unwrap_or(&empty);
        if get(collection, "version").as_u64() != Some(1)
            || get(collection, "kind").as_str() != Some(expected_kind)
        {
            return Err(invalid("collection version or note kind differs"));
        }
        let markers = get(collection, "markers")
            .as_array()
            .ok_or_else(|| invalid("marker list is missing"))?;
        let runs = get(paragraph.block, "runs")
            .as_array()
            .ok_or_else(|| invalid("paragraph runs are missing"))?;
        if matches!(get(paragraph.block, "type").as_str(), Some("image" | "divider" | "pageBreak" | "columnBreak"))
            && !paragraph.text.is_empty()
        {
            return Err(invalid("structural marker paragraph contains unexpected text"));
        }
        let positions = NotePositions::from_runs(runs)?;
        let mut previous = None;
        let mut events = Vec::with_capacity(markers.len().min(4096));
        for marker in markers {
            let id = get(marker, "id")
                .as_str()
                .filter(|id| {
                    !id.trim().is_empty() && id.len() <= 16_384 && !id.contains(['\r', '\n', '\0'])
                })
                .ok_or_else(|| invalid("marker identity is invalid"))?;
            if ids.len() >= 4096 || !ids.insert(id.to_owned()) {
                return Err(invalid("marker identities exceed budget or repeat"));
            }
            let offset = optional_reference_count(marker, "offset")?
                .ok_or_else(|| invalid("marker offset is missing"))?;
            let rank = optional_reference_count(marker, "noteReferenceCount")?
                .ok_or_else(|| invalid("marker rank is missing"))?;
            positions.boundary_rank(offset, Some(rank))?;
            if slice_utf16(&paragraph.text, offset, offset).is_none() {
                return Err(invalid("marker splits a UTF-16 scalar"));
            }
            if previous.is_some_and(|previous| previous > (offset, rank)) {
                return Err(invalid("marker order differs from paragraph order"));
            }
            previous = Some((offset, rank));
            let source = get(marker, "source");
            let provenance = get(source, "officeParsedBodyMarkerSource");
            if !provenance.is_null() {
                if get(provenance, "version").as_u64() != Some(1) {
                    return Err(invalid("marker provenance version is invalid"));
                }
                get(provenance, "id")
                    .as_str()
                    .filter(|id| !id.trim().is_empty())
                    .ok_or_else(|| invalid("marker source identity is missing"))?;
            }
            let xml = marker_writer::positioned_body_marker(context, value, kind, source, id)?;
            let xml = context.revisions.body_markers.wrap_insertion(
                kind,
                note_id,
                &paragraph.id,
                id,
                xml,
            )?;
            events.push(BodyMarkerEvent {
                offset,
                rank,
                xml,
                deleted_order: None,
            });
        }
        for deletion in deletions {
            let anchor = &deletion.anchor;
            positions.boundary_rank(anchor.offset, Some(anchor.note_reference_count))?;
            if slice_utf16(&paragraph.text, anchor.offset, anchor.offset).is_none() {
                return Err(invalid("removed marker splits a UTF-16 scalar"));
            }
            let mut visible_note = value.clone();
            visible_note["showBodyReference"] = Value::Bool(true);
            let xml = marker_writer::positioned_body_marker(
                context,
                &visible_note,
                kind,
                &deletion.source,
                &deletion.marker_id,
            )?;
            events.push(BodyMarkerEvent {
                offset: anchor.offset,
                rank: anchor.note_reference_count,
                xml: deletion.wrap(&xml)?,
                deleted_order: Some(anchor.body_marker_count),
            });
        }
        if plan.insert(paragraph.id, events).is_some() {
            return Err(invalid("marker paragraph identity repeats"));
        }
    }
    if !layout.is_null() {
        if get(layout, "version").as_u64() != Some(1)
            || get(layout, "complete").as_bool() != Some(true)
        {
            return Err(invalid("native marker layout is incomplete"));
        }
        let expected = get(layout, "occurrenceIds")
            .as_array()
            .filter(|ids| ids.len() <= 4096)
            .ok_or_else(|| invalid("native occurrence identities are invalid"))?;
        let mut claimed = HashSet::new();
        for id in expected {
            let id = id
                .as_str()
                .ok_or_else(|| invalid("native occurrence identity must be text"))?;
            if !claimed.insert(id) {
                return Err(invalid("native occurrence identity repeats"));
            }
        }
        // The immutable import layout is not the authored current collection:
        // edits can delete or copy points. Explicit empty collections represent
        // those edits; losing every collection is an unproven projection.
        if plan.is_empty() && !expected.is_empty() {
            return Err(invalid(
                "native layout has no current paragraph collections",
            ));
        }
    }
    let explicit = !plan.is_empty() || !layout.is_null();
    context.note_body_markers = plan;
    Ok(explicit)
}

pub(in super::super) fn break_markers(
    context: &mut WriteContext<'_>,
    block: &Value,
) -> Result<String, ExportError> {
    let events = get(block, "id")
        .as_str()
        .and_then(|id| context.note_body_markers.remove(id));
    let Some(events) = events else {
        if get(block, "metadata")
            .get("officeNoteBodyMarkers")
            .is_some()
        {
            return Err(invalid("structural marker has no matching note owner"));
        }
        return Ok(String::new());
    };
    // Standalone image and break paragraphs have no editable text or reference offsets.
    // Deletions retain their ordinal relative to the visible markers.
    let visible = events
        .iter()
        .filter(|event| event.deleted_order.is_none())
        .count();
    let mut events = events.into_iter().enumerate().collect::<Vec<_>>();
    events.sort_by_key(|(index, event)| {
        (
            event.deleted_order.unwrap_or(*index),
            event.deleted_order.is_none(),
        )
    });
    let mut xml = String::new();
    for (_, event) in events {
        if event.offset != 0
            || event.rank != 0
            || event.deleted_order.is_some_and(|rank| rank > visible)
        {
            return Err(invalid(
                "marker must use the structural paragraph boundary",
            ));
        }
        xml.push_str(&event.xml);
    }
    Ok(xml)
}
