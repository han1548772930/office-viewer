//! Native note-story PAGEREF returns the main-body reference page. The
//! published glyph supplies its cache and the physical/logical target deltas.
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
    pub reference_block_id: String,
    pub reference_run_id: String,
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
            _ => return Err(invalid("note PAGEREF source kind")),
        };
        if anchor.owner != owner
            || anchor.carrier.as_deref() != Some("headerPageField")
            || [
                &self.note_id,
                &self.reference_block_id,
                &self.reference_run_id,
            ]
            .iter()
            .any(|id| id.is_empty() || id.len() > 4096)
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
            return Err(invalid("note PAGEREF reference page/delta/carrier"));
        }
        Ok(())
    }

    pub fn validate_model(&self, anchor: &PageAnchor, model: &Value) -> Result<(), ExportError> {
        self.validate_geometry(anchor)?;
        let notes = get(model, &anchor.owner);
        let note = notes
            .as_object()
            .and_then(|notes| notes.get(&self.note_id))
            .or_else(|| {
                notes.as_array().and_then(|notes| {
                    notes
                        .iter()
                        .find(|note| get(note, "id").as_str() == Some(self.note_id.as_str()))
                })
            })
            .ok_or_else(|| invalid("note PAGEREF normal-note source vanished"))?;
        let blocks = get(get(note, "content"), "blocks")
            .as_array()
            .ok_or_else(|| invalid("note PAGEREF source blocks are missing"))?;
        if find_block(blocks, &anchor.block_id, 0)?.is_none()
            || get(note, "referenceBlockId").as_str() != Some(self.reference_block_id.as_str())
            || get(note, "referenceRunId").as_str() != Some(self.reference_run_id.as_str())
        {
            return Err(invalid(
                "note PAGEREF source belongs to another note or reference",
            ));
        }
        let block = find_block(
            get(model, "blocks").as_array().map_or(&[], Vec::as_slice),
            &self.reference_block_id,
            0,
        )?
        .ok_or_else(|| invalid("note PAGEREF main-body reference block vanished"))?;
        let matches = get(block, "runs")
            .as_array()
            .into_iter()
            .flatten()
            .filter(|run| {
                get(run, "id").as_str() == Some(self.reference_run_id.as_str())
                    || get(get(run, "metadata"), "officeStoryRunSourceId").as_str()
                        == Some(self.reference_run_id.as_str())
            })
            .count();
        if matches != 1 {
            return Err(invalid(
                "note PAGEREF main-body reference run has no unique owner",
            ));
        }
        Ok(())
    }
}

fn find_block<'a>(
    blocks: &'a [Value],
    id: &str,
    depth: usize,
) -> Result<Option<&'a Value>, ExportError> {
    if depth > 64 {
        return Err(invalid("note PAGEREF source nesting"));
    }
    for block in blocks {
        if get(block, "id").as_str() == Some(id) {
            return Ok(Some(block));
        }
        if get(block, "type").as_str() == Some("table") {
            for group in table_writer::content_groups(get(get(block, "metadata"), "table"))? {
                if let Some(found) = find_block(group.blocks, id, depth + 1)? {
                    return Ok(Some(found));
                }
            }
        }
    }
    Ok(None)
}
