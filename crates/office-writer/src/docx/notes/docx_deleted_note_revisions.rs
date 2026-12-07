//! Keep removed note bodies in their native parts and mark the original reference as deleted.

use std::collections::{HashMap, VecDeque};

use serde::Deserialize;
use serde_json::{Map, Value, json};

use super::{
    ExportError, NoteKind, WriteContext, body_marker_revisions, get, note_reference, note_writer,
};

const MAX_REVISIONS: usize = 20_000;

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
pub(super) struct Deletion {
    pub(super) id: String,
    kind: String,
    note_kind: String,
    note_id: String,
    reference: Value,
    anchor: Anchor,
    author: String,
    date: Option<String>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct Anchor {
    block_id: String,
    offset: usize,
    note_reference_count: usize,
    body_marker_count: usize,
}

pub(super) struct Event {
    revision: Deletion,
    native_id: u32,
    kind: NoteKind,
    pub(super) offset: usize,
    pub(super) note_reference_count: usize,
    pub(super) body_marker_count: usize,
}

impl Event {
    pub(super) fn render(
        &self,
        context: &mut WriteContext<'_>,
    ) -> Result<(i64, String), ExportError> {
        let change = &self.revision;
        let owner = (self.kind, change.note_id.clone());
        let id = context
            .note_ids
            .get(&owner)
            .copied()
            .ok_or_else(invalid_archive)?;
        let properties = context
            .note_reference_properties
            .get(&owner)
            .cloned()
            .unwrap_or_default();
        let runs = std::slice::from_ref(&change.reference);
        context
            .revisions
            .notes
            .validate_block(&change.anchor.block_id, runs)?;
        context
            .revisions
            .note_moves
            .validate_block(&change.anchor.block_id, runs)?;
        let xml =
            note_writer::reference_run(context, &change.reference, self.kind, id, &properties)?;
        // ONLYOFFICE Annotations.cpp retains a moveTo/ins child inside del.
        // The retained destination must consume the same reference plan as a
        // live run so both native move ranges keep their real package owners.
        let xml = context.revisions.note_moves.wrap_destination(
            &change.reference,
            self.kind,
            &change.note_id,
            &context.relationship_owner,
            xml,
        )?;
        let xml =
            context
                .revisions
                .notes
                .wrap(&change.reference, self.kind, &change.note_id, xml)?;
        let deleted = body_marker_revisions::deleted_runs(&xml)?;
        Ok((
            i64::from(self.native_id),
            body_marker_revisions::wrapper(
                "del",
                self.native_id,
                &change.author,
                change.date.as_deref(),
                &deleted,
            ),
        ))
    }
}

#[derive(Default)]
pub(super) struct Plan(HashMap<String, Vec<Event>>);

impl Plan {
    pub(super) fn add(&mut self, revision: Deletion, native_id: u32) -> Result<(), ExportError> {
        let kind = kind(&revision.note_kind)?;
        if revision.kind != "deletion"
            || revision.note_id.trim().is_empty()
            || revision.anchor.block_id.trim().is_empty()
            || revision.author.len() > 1024
            || revision.author.chars().any(char::is_control)
            || revision
                .date
                .as_deref()
                .is_some_and(|date| date.len() > 64 || date.chars().any(char::is_control))
            || note_reference(&revision.reference) != Some((kind, revision.note_id.clone()))
        {
            return Err(invalid_archive());
        }
        self.0
            .entry(revision.anchor.block_id.clone())
            .or_default()
            .push(Event {
                offset: revision.anchor.offset,
                note_reference_count: revision.anchor.note_reference_count,
                body_marker_count: revision.anchor.body_marker_count,
                revision,
                native_id,
                kind,
            });
        Ok(())
    }

    pub(super) fn take(&mut self, block_id: &str) -> Vec<Event> {
        self.0.remove(block_id).unwrap_or_default()
    }

    pub(super) fn is_consumed(&self) -> bool {
        self.0.is_empty()
    }
}

fn kind(value: &str) -> Result<NoteKind, ExportError> {
    match value {
        "footnote" => Ok(NoteKind::Footnote),
        "endnote" => Ok(NoteKind::Endnote),
        _ => Err(invalid_archive()),
    }
}

fn invalid_archive() -> ExportError {
    ExportError::invalid("DOCX_NOTE_REVISION: invalid or conflicting deletion archive")
}

fn object(value: &mut Value) -> Result<&mut Map<String, Value>, ExportError> {
    if value.is_null() {
        *value = json!({});
    }
    value.as_object_mut().ok_or_else(invalid_archive)
}

fn array(value: &mut Value) -> Result<&mut Vec<Value>, ExportError> {
    if value.is_null() {
        *value = json!([]);
    }
    value.as_array_mut().ok_or_else(invalid_archive)
}

fn identity(entry: &Value) -> Result<String, ExportError> {
    get(entry, "id")
        .as_str()
        .filter(|id| !id.trim().is_empty())
        .map(str::to_owned)
        .ok_or_else(invalid_archive)
}

fn append_unique(dst: &mut Value, src: &mut Value) -> Result<(), ExportError> {
    let saved = array(src)?;
    // Indexing an absent destination inserts JSON null. Normalize it even when
    // this archive has no members, so later structure/control writers see the
    // same empty collection as a document that never had archived notes.
    let output = array(dst)?;
    if saved.is_empty() {
        return Ok(());
    }
    for entry in saved.drain(..) {
        let id = identity(&entry)?;
        if let Some(previous) = output
            .iter()
            .find(|previous| get(previous, "id").as_str() == Some(&id))
        {
            if previous != &entry {
                return Err(invalid_archive());
            }
        } else {
            output.push(entry);
        }
    }
    Ok(())
}

fn merge_comments(model: &mut Value, saved: &mut Value) -> Result<(), ExportError> {
    if array(saved)?.is_empty() {
        return Ok(());
    }
    let comments = object(&mut model["comments"])?;
    for mut entry in array(saved)?.drain(..) {
        let index = identity(&entry["comment"])?;
        let current = comments.get_mut(&index);
        let remaining = get(&entry, "remaining")
            .as_bool()
            .ok_or_else(invalid_archive)?;
        if let Some(current) = current {
            if !remaining {
                return Err(invalid_archive());
            }
            let anchors = array(&mut current["anchor"])?;
            for mut anchor in array(&mut entry["anchors"])?.drain(..) {
                let index = get(&anchor, "index")
                    .as_u64()
                    .and_then(|index| usize::try_from(index).ok())
                    .ok_or_else(invalid_archive)?;
                anchors.insert(index.min(anchors.len()), anchor["value"].take());
            }
        } else if !remaining {
            comments.insert(index, entry["comment"].take());
        }
    }
    Ok(())
}

fn merge_drawings(model: &mut Value, saved: &mut Value) -> Result<(), ExportError> {
    for mut entry in array(saved)?.drain(..) {
        let state = object(&mut model["drawingState"])?;
        state.entry("version").or_insert(json!(1));
        state.entry("revision").or_insert(json!(0));
        let state = &mut model["drawingState"];
        append_unique(&mut state["groups"], &mut entry["state"]["groups"])?;
        let preceding = entry["preceding"].take();
        let roots = array(&mut state["rootOrder"])?;
        let index = roots
            .iter()
            .position(|root| root == &preceding)
            .map_or(0, |index| index + 1);
        let incoming = array(&mut entry["state"]["rootOrder"])?;
        if incoming.iter().any(|root| roots.contains(root)) {
            return Err(invalid_archive());
        }
        roots.splice(index..index, incoming.drain(..));
    }
    Ok(())
}

/// The projection is private to export. The final document model continues
/// to exclude the removed graph, and all retained content uses normal OPC writers.
pub(super) fn expand_archives(model: &mut Value) -> Result<(), ExportError> {
    let Some(changes) = model
        .get_mut("metadata")
        .and_then(|metadata| metadata.get_mut("documentRevisions"))
        .and_then(|state| state.get_mut("noteDeletions"))
    else {
        return Ok(());
    };
    let mut queue: VecDeque<Value> = array(changes)?.drain(..).collect();
    let mut expanded = Vec::new();
    while let Some(mut change) = queue.pop_front() {
        if expanded.len() + queue.len() >= MAX_REVISIONS {
            return Err(invalid_archive());
        }
        let mut archive = change["archive"].take();
        let root_kind = kind(
            get(&change, "noteKind")
                .as_str()
                .ok_or_else(invalid_archive)?,
        )?;
        let root = get(&change, "noteId")
            .as_str()
            .ok_or_else(invalid_archive)?;
        let mut found = false;
        for mut entry in array(&mut archive["notes"])?.drain(..) {
            let owner = kind(get(&entry, "kind").as_str().ok_or_else(invalid_archive)?)?;
            let note_id = identity(&entry["note"])?;
            found |= owner == root_kind && note_id == root;
            if object(&mut model[owner.collection()])?
                .insert(note_id, entry["note"].take())
                .is_some()
            {
                return Err(invalid_archive());
            }
        }
        if !found {
            return Err(invalid_archive());
        }
        append_unique(&mut model["contentControls"], &mut archive["controls"])?;
        append_unique(&mut model["shapes"], &mut archive["shapes"])?;
        append_unique(&mut model["charts"], &mut archive["charts"])?;
        if !array(&mut archive["bookmarks"])?.is_empty() {
            let bookmarks = object(&mut model["metadata"]["officeBookmarks"])?;
            bookmarks.entry("version").or_insert(json!(1));
            append_unique(
                bookmarks.entry("bookmarks").or_insert(Value::Null),
                &mut archive["bookmarks"],
            )?;
        }
        merge_comments(model, &mut archive["comments"])?;
        merge_drawings(model, &mut archive["drawings"])?;
        for entry in array(&mut archive["embeds"])?.drain(..) {
            let id = get(&entry, "embedId")
                .as_str()
                .ok_or_else(invalid_archive)?;
            let output = object(&mut model["metadata"]["officeEmbedResource"]["embeds"])?;
            if get(output.get(id).unwrap_or(&Value::Null), "lifecycle").as_str()
                != Some("soft-deleted")
            {
                return Err(invalid_archive());
            }
            output.insert(id.to_owned(), entry);
        }
        let state = &mut model["metadata"]["documentRevisions"];
        for field in [
            "changes",
            "paragraphs",
            "paragraphFormats",
            "notes",
            "noteMoves",
            "bodyMarkers",
            "unresolved",
        ] {
            let source = &mut archive["revisions"][field];
            if !array(source)?.is_empty() {
                append_unique(&mut state[field], source)?;
            }
        }
        queue.extend(array(&mut archive["revisions"]["noteDeletions"])?.drain(..));
        expanded.push(change);
    }
    model["metadata"]["documentRevisions"]["noteDeletions"] = Value::Array(expanded);
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn empty_archives_normalize_missing_collections_without_accepting_wrong_types() {
        let mut destination = Value::Null;
        append_unique(&mut destination, &mut json!([])).expect("absent collection is normalized");
        assert_eq!(
            destination,
            json!([]),
            "downstream writers require an array, not inserted null"
        );
        for mut invalid in [json!({}), json!(false), json!("invalid")] {
            assert!(
                append_unique(&mut invalid, &mut json!([])).is_err(),
                "even empty archives cannot mask an invalid destination"
            );
        }
    }
}
