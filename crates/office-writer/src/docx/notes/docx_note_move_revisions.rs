//! Native paired moves of a single reference to an existing note.

use std::collections::{HashMap, HashSet};

use serde::Deserialize;
use serde_json::Value;

use super::{
    ExportError, NoteKind, WriteContext, body_marker_revisions, get, note_reference, note_writer,
    xml_attribute,
};

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
pub(super) struct Movement {
    pub(super) id: String,
    note_kind: String,
    note_id: String,
    reference: Value,
    pub(super) from: Origin,
    block_id: String,
    pub(super) reference_run_id: String,
    author: String,
    date: Option<String>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
pub(super) struct Origin {
    block_id: String,
    pub(super) offset: usize,
    pub(super) note_reference_count: usize,
    pub(super) body_marker_count: usize,
}

struct Destination {
    group: u32,
    block_id: String,
    owner: (NoteKind, String),
    author: String,
    date: Option<String>,
}

/// ONLYOFFICE core 17bd0351 Annotations.cpp uses separate range IDs and
/// pairs the two named ranges through their shared w:name.
fn paired_xml(side: &str, group: u32, author: &str, date: Option<&str>, runs: &str) -> String {
    let wrapper_id = if side == "moveFrom" { group } else { group + 2 };
    let range_id = wrapper_id + 1;
    let wrapper = body_marker_revisions::wrapper(side, wrapper_id, author, date, runs);
    let author = xml_attribute(author);
    let date = date
        .map(|date| format!(" w:date=\"{}\"", xml_attribute(date)))
        .unwrap_or_default();
    format!(
        "<w:{side}RangeStart w:id=\"{range_id}\" w:name=\"officeNoteMove{group}\" w:author=\"{author}\"{date}/>{wrapper}<w:{side}RangeEnd w:id=\"{range_id}\"/>"
    )
}

fn invalid_move() -> ExportError {
    ExportError::invalid("DOCX_NOTE_MOVE: movement lacks a unique reference and matched origin")
}

#[derive(Default)]
pub(super) struct Plan {
    origins: HashMap<String, Vec<(u32, Movement)>>,
    destinations: HashMap<String, Destination>,
    moved_notes: HashSet<(NoteKind, String)>,
    source_parts: HashMap<u32, String>,
    destination_parts: HashMap<u32, String>,
}

impl Plan {
    pub(super) fn add(&mut self, group: u32, movement: Movement) -> Result<(), ExportError> {
        let kind = match movement.note_kind.as_str() {
            "footnote" => NoteKind::Footnote,
            "endnote" => NoteKind::Endnote,
            _ => return Err(invalid_move()),
        };
        let owner = (kind, movement.note_id.clone());
        if movement.note_id.trim().is_empty()
            || movement.from.block_id.trim().is_empty()
            || movement.block_id.trim().is_empty()
            || movement.reference_run_id.trim().is_empty()
            || movement.author.len() > 1024
            || movement.author.chars().any(char::is_control)
            || movement
                .date
                .as_deref()
                .is_some_and(|date| date.len() > 64 || date.chars().any(char::is_control))
            || note_reference(&movement.reference).as_ref() != Some(&owner)
            || self.destinations.contains_key(&movement.reference_run_id)
            || !self.moved_notes.insert(owner.clone())
        {
            return Err(invalid_move());
        }
        self.destinations.insert(
            movement.reference_run_id.clone(),
            Destination {
                group,
                block_id: movement.block_id.clone(),
                owner,
                author: movement.author.clone(),
                date: movement.date.clone(),
            },
        );
        self.origins
            .entry(movement.from.block_id.clone())
            .or_default()
            .push((group, movement));
        Ok(())
    }

    pub(super) fn validate_block(&self, block_id: &str, runs: &[Value]) -> Result<(), ExportError> {
        for run in runs {
            if let Some(destination) = get(run, "id")
                .as_str()
                .and_then(|id| self.destinations.get(id))
            {
                if destination.block_id != block_id {
                    return Err(invalid_move());
                }
            }
        }
        Ok(())
    }

    pub(super) fn take(&mut self, block_id: &str) -> Vec<(u32, Movement)> {
        self.origins.remove(block_id).unwrap_or_default()
    }

    pub(super) fn wrap_destination(
        &mut self,
        run: &Value,
        kind: NoteKind,
        note_id: &str,
        part: &str,
        xml: String,
    ) -> Result<String, ExportError> {
        let Some(destination) = get(run, "id")
            .as_str()
            .and_then(|id| self.destinations.remove(id))
        else {
            return Ok(xml);
        };
        if destination.owner.0 != kind || destination.owner.1 != note_id {
            return Err(invalid_move());
        }
        self.destination_parts
            .insert(destination.group, part.to_owned());
        Ok(paired_xml(
            "moveTo",
            destination.group,
            &destination.author,
            destination.date.as_deref(),
            &xml,
        ))
    }

    pub(super) fn is_consumed(&self) -> bool {
        self.origins.is_empty()
            && self.destinations.is_empty()
            && self.source_parts.len() == self.destination_parts.len()
            && self
                .source_parts
                .keys()
                .all(|group| self.destination_parts.contains_key(group))
    }
}

pub(super) fn render_origin(
    context: &mut WriteContext<'_>,
    group: u32,
    movement: &Movement,
) -> Result<String, ExportError> {
    let owner = note_reference(&movement.reference).ok_or_else(invalid_move)?;
    let native_id = context
        .note_ids
        .get(&owner)
        .copied()
        .ok_or_else(invalid_move)?;
    let properties = context
        .note_reference_properties
        .get(&owner)
        .cloned()
        .unwrap_or_default();
    let reference = note_writer::reference_run(
        context,
        &movement.reference,
        owner.0,
        native_id,
        &properties,
    )?;
    let runs = body_marker_revisions::deleted_runs(&reference)?;
    context
        .revisions
        .note_moves
        .source_parts
        .insert(group, context.relationship_owner.clone());
    Ok(paired_xml(
        "moveFrom",
        group,
        &movement.author,
        movement.date.as_deref(),
        &runs,
    ))
}
