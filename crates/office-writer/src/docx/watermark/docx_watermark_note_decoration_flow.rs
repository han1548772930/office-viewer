//! A physical separator/notice occurrence stays tied to a unique normal-note
//! bookmark. The current layout supplies both physical and logical page deltas.
use serde::Deserialize;
use serde_json::Value;

use super::super::{get, table_writer};
use super::{PageAnchor, invalid};
use crate::ExportError;

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub(super) struct Source {
    pub note_kind: String,
    pub note_id: String,
    pub decoration: String,
    pub source_page_index: u32,
    pub source_page_number: u32,
    pub physical_page_delta: i64,
    pub page_number_delta: i64,
}

impl Source {
    pub fn validate_geometry(&self, anchor: &PageAnchor) -> Result<(), ExportError> {
        let owner = match self.note_kind.as_str() {
            "footnote" => "footnotes",
            "endnote" => "endnotes",
            _ => return Err(invalid("decoration occurrence note kind")),
        };
        if anchor.owner != owner
            || anchor.carrier.as_deref() != Some("headerPageField")
            || self.note_id.is_empty()
            || self.note_id.len() > 4096
            || !["separator", "continuationSeparator", "continuationNotice"]
                .contains(&self.decoration.as_str())
            || self.source_page_index >= 40_000
            || self.physical_page_delta.unsigned_abs() > 4096
            || i64::from(self.source_page_index) + self.physical_page_delta
                != i64::from(anchor.page_index)
            || !(1..=2_147_483_647).contains(&self.source_page_number)
            || self.page_number_delta.unsigned_abs() > 2_147_483_647
            || anchor.page_number.is_none_or(|number| {
                i64::from(self.source_page_number) + self.page_number_delta != i64::from(number)
            })
        {
            return Err(invalid("decoration occurrence source page/delta/carrier"));
        }
        Ok(())
    }

    pub fn validate_model(&self, anchor: &PageAnchor, model: &Value) -> Result<(), ExportError> {
        self.validate_geometry(anchor)?;
        let collection = get(model, &anchor.owner);
        let note = if let Some(notes) = collection.as_object() {
            notes.get(&self.note_id)
        } else {
            collection.as_array().and_then(|notes| {
                notes
                    .iter()
                    .find(|note| get(note, "id").as_str() == Some(self.note_id.as_str()))
            })
        }
        .ok_or_else(|| invalid("decoration occurrence normal note vanished"))?;
        let blocks = get(get(note, "content"), "blocks")
            .as_array()
            .ok_or_else(|| invalid("decoration occurrence normal-note blocks are missing"))?;
        if !contains_block(blocks, &anchor.block_id, 0)? {
            return Err(invalid(
                "decoration occurrence bookmark belongs to another note",
            ));
        }
        let settings = get(get(model, "noteSettings"), &self.note_kind);
        if self.decoration == "continuationNotice" && get(settings, &self.decoration).is_null() {
            return Err(invalid(
                "decoration occurrence has no author continuation notice",
            ));
        }
        Ok(())
    }
}

fn contains_block(blocks: &[Value], id: &str, depth: usize) -> Result<bool, ExportError> {
    if depth > 64 {
        return Err(invalid("decoration occurrence source nesting"));
    }
    for block in blocks {
        if get(block, "id").as_str() == Some(id) {
            return Ok(true);
        }
        if get(block, "type").as_str() == Some("table") {
            let groups = table_writer::content_groups(get(get(block, "metadata"), "table"))?;
            for group in groups {
                if contains_block(group.blocks, id, depth + 1)? {
                    return Ok(true);
                }
            }
        }
    }
    Ok(false)
}
