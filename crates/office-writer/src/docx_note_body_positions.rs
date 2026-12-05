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
    let mut ids = HashSet::new();
    let layout = get(
        get(get(value, "metadata"), "officeNoteSource"),
        "bodyMarkerLayout",
    );
    for paragraph in text_fields::story_paragraphs(blocks)? {
        let Some(collection) = get(paragraph.block, "metadata").get("officeNoteBodyMarkers") else {
            continue;
        };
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
            events.push(BodyMarkerEvent { offset, rank, xml });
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
