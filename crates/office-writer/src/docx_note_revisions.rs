//! Native insertion wrappers own a note reference and its existing note graph.
use std::collections::HashMap;

use serde::Deserialize;
use serde_json::Value;

use super::{ExportError, NoteKind, get, xml_attribute};

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
pub(super) struct NoteInsertion {
    pub(super) id: String,
    kind: String,
    note_kind: String,
    note_id: String,
    block_id: String,
    reference_run_id: String,
    author: String,
    date: Option<String>,
}

#[derive(Default)]
pub(super) struct Plan {
    by_run: HashMap<String, (u32, NoteInsertion)>,
}

impl Plan {
    pub(super) fn contains_reference(&self, id: &str) -> bool {
        self.by_run.contains_key(id)
    }
    pub(super) fn add(&mut self, change: NoteInsertion, native_id: u32) -> Result<(), ExportError> {
        if change.kind != "insertion"
            || !matches!(change.note_kind.as_str(), "footnote" | "endnote")
            || change.note_id.is_empty()
            || change.block_id.is_empty()
            || change.reference_run_id.is_empty()
            || change.author.len() > 1024
            || change.author.chars().any(char::is_control)
            || change
                .date
                .as_deref()
                .is_some_and(|date| date.len() > 64 || date.chars().any(char::is_control))
            || self.by_run.contains_key(&change.reference_run_id)
        {
            return Err(ExportError::invalid(
                "DOCX_NOTE_REVISION: invalid insertion identity, owner or author",
            ));
        }
        self.by_run
            .insert(change.reference_run_id.clone(), (native_id, change));
        Ok(())
    }

    pub(super) fn validate_block(&self, block_id: &str, runs: &[Value]) -> Result<(), ExportError> {
        for run in runs {
            if let Some((_, change)) = get(run, "id").as_str().and_then(|id| self.by_run.get(id)) {
                if change.block_id != block_id {
                    return Err(ExportError::invalid(
                        "DOCX_NOTE_REVISION: reference belongs to another paragraph",
                    ));
                }
            }
        }
        Ok(())
    }

    pub(super) fn wrap(
        &mut self,
        run: &Value,
        kind: NoteKind,
        source_id: &str,
        xml: String,
    ) -> Result<String, ExportError> {
        let Some(id) = get(run, "id").as_str() else {
            return Ok(xml);
        };
        let Some((native_id, change)) = self.by_run.remove(id) else {
            return Ok(xml);
        };
        if change.note_id != source_id || kind.collection() != format!("{}s", change.note_kind) {
            return Err(ExportError::invalid(
                "DOCX_NOTE_REVISION: insertion references another note",
            ));
        }
        let date = change
            .date
            .map(|date| format!(" w:date=\"{}\"", xml_attribute(&date)))
            .unwrap_or_default();
        Ok(format!(
            "<w:ins w:id=\"{native_id}\" w:author=\"{}\"{date}>{xml}</w:ins>",
            xml_attribute(&change.author)
        ))
    }

    pub(super) fn is_consumed(&self) -> bool {
        self.by_run.is_empty()
    }
}
