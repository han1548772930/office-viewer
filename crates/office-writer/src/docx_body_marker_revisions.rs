//! Tracked note-body symbols use the same paragraph boundary events as text.
use std::collections::HashMap;

use serde::Deserialize;
use serde_json::Value;

use super::{ExportError, NoteKind, source_xml, xml_attribute};

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
pub(super) struct Revision {
    pub id: String,
    note_kind: String,
    note_id: String,
    marker_id: String,
    author: String,
    date: Option<String>,
    #[serde(flatten)]
    change: Change,
}

#[derive(Deserialize)]
#[serde(tag = "kind", rename_all = "camelCase")]
enum Change {
    Insertion {
        #[serde(rename = "blockId")]
        block_id: String,
    },
    Deletion {
        anchor: Anchor,
        source: Value,
    },
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
pub(super) struct Anchor {
    block_id: String,
    pub offset: usize,
    pub note_reference_count: usize,
    pub body_marker_count: usize,
}

pub(super) struct RemovedMarker {
    pub anchor: Anchor,
    pub marker_id: String,
    pub source: Value,
    native_id: u32,
    author: String,
    date: Option<String>,
}

pub(super) fn wrapper(
    kind: &str,
    native_id: u32,
    author: &str,
    date: Option<&str>,
    xml: &str,
) -> String {
    let date = date
        .map(|date| format!(" w:date=\"{}\"", xml_attribute(date)))
        .unwrap_or_default();
    format!(
        "<w:{kind} w:id=\"{native_id}\" w:author=\"{}\"{date}>{xml}</w:{kind}>",
        xml_attribute(author)
    )
}

impl RemovedMarker {
    pub(super) fn wrap(&self, xml: &str) -> Result<String, ExportError> {
        Ok(wrapper(
            "del",
            self.native_id,
            &self.author,
            self.date.as_deref(),
            &deleted_runs(xml)?,
        ))
    }
}

pub(super) fn deleted_runs(xml: &str) -> Result<String, ExportError> {
    let mut root = source_xml::parse_xml(
        &format!("<w:p {}>{xml}</w:p>", super::CONTENT_NAMESPACES),
        false,
    )
    .map_err(ExportError::invalid)?;
    fn mark(element: &mut source_xml::Element) {
        if element.is_word("t") {
            element.name = "w:delText".into();
            element.local = "delText".into();
        }
        for node in &mut element.content {
            if let source_xml::Content::Element(child) = node {
                mark(child);
            }
        }
    }
    mark(&mut root);
    let mut content = String::new();
    for node in &root.content {
        if let source_xml::Content::Element(child) = node {
            content.push_str(&child.render(None));
        }
    }
    Ok(content)
}

#[derive(Default)]
pub(super) struct Plan {
    inserted: HashMap<String, (u32, Revision)>,
    deleted: HashMap<String, Vec<(u32, Revision)>>,
}

impl Plan {
    pub(super) fn add(&mut self, revision: Revision, native_id: u32) -> Result<(), ExportError> {
        if !matches!(revision.note_kind.as_str(), "footnote" | "endnote")
            || revision.note_id.trim().is_empty()
            || revision.marker_id.trim().is_empty()
            || revision.author.len() > 1024
            || revision.author.chars().any(char::is_control)
            || revision
                .date
                .as_deref()
                .is_some_and(|date| date.len() > 64 || date.chars().any(char::is_control))
        {
            return Err(ExportError::invalid(
                "DOCX_BODY_MARKER_REVISION: invalid owner, identity or author",
            ));
        }
        match &revision.change {
            Change::Insertion { block_id } => {
                if block_id.is_empty() || self.inserted.contains_key(&revision.marker_id) {
                    return Err(ExportError::invalid(
                        "DOCX_BODY_MARKER_REVISION: duplicated marker insertion",
                    ));
                }
                self.inserted
                    .insert(revision.marker_id.clone(), (native_id, revision));
            }
            Change::Deletion { anchor, source } => {
                if anchor.block_id.is_empty() || !source.is_object() {
                    return Err(ExportError::invalid(
                        "DOCX_BODY_MARKER_REVISION: invalid removal anchor or source",
                    ));
                }
                self.deleted
                    .entry(anchor.block_id.clone())
                    .or_default()
                    .push((native_id, revision));
            }
        }
        Ok(())
    }

    pub(super) fn wrap_insertion(
        &mut self,
        kind: NoteKind,
        note_id: &str,
        block_id: &str,
        marker_id: &str,
        xml: String,
    ) -> Result<String, ExportError> {
        let Some((native_id, change)) = self.inserted.remove(marker_id) else {
            return Ok(xml);
        };
        if change.note_id != note_id
            || kind.collection() != format!("{}s", change.note_kind)
            || !matches!(change.change, Change::Insertion { block_id: ref expected } if expected == block_id)
        {
            return Err(ExportError::invalid(
                "DOCX_BODY_MARKER_REVISION: insertion owner differs",
            ));
        }
        Ok(wrapper(
            "ins",
            native_id,
            &change.author,
            change.date.as_deref(),
            &xml,
        ))
    }

    pub(super) fn take_deletions(
        &mut self,
        kind: NoteKind,
        note_id: &str,
        block_id: &str,
    ) -> Result<Vec<RemovedMarker>, ExportError> {
        let mut result = Vec::new();
        for (native_id, change) in self.deleted.remove(block_id).unwrap_or_default() {
            if change.note_id != note_id || kind.collection() != format!("{}s", change.note_kind) {
                return Err(ExportError::invalid(
                    "DOCX_BODY_MARKER_REVISION: removal owner differs",
                ));
            }
            let Change::Deletion { anchor, source } = change.change else {
                return Err(ExportError::invalid(
                    "DOCX_BODY_MARKER_REVISION: missing removal anchor",
                ));
            };
            result.push(RemovedMarker {
                anchor,
                source,
                marker_id: change.marker_id,
                native_id,
                author: change.author,
                date: change.date,
            });
        }
        Ok(result)
    }

    pub(super) fn is_consumed(&self) -> bool {
        self.inserted.is_empty() && self.deleted.is_empty()
    }
}
