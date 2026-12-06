//! Rebase old flat story locks through inserted native presentation paragraphs.
//! Paragraph identity/local UTF-16 positions are stable; field input objects use
//! the exact field-range collector already used by the ordinary lock writer.
use std::collections::{HashMap, HashSet};

use serde_json::{Value, json};

use super::super::{block_hosts, get, slice_utf16, text_fields};
use crate::ExportError;

fn input_offset(
    offset: usize,
    ranges: &[block_hosts::FieldRange],
    ending: bool,
) -> Result<usize, ExportError> {
    let mut removed = 0i128;
    for range in ranges {
        if offset < range.start {
            break;
        }
        if offset < range.end || range.start == range.end && offset == range.start {
            let count = if ending {
                ranges
                    .iter()
                    .filter(|other| other.start == range.start && other.end == range.end)
                    .count()
            } else {
                0
            };
            return usize::try_from(range.start as i128 - removed + count as i128)
                .map_err(|_| super::error("field input position exceeds its index capacity"));
        }
        removed += range.end as i128 - range.start as i128 - 1;
    }
    usize::try_from(offset as i128 - removed)
        .map_err(|_| super::error("field input position exceeds its index capacity"))
}

pub(super) fn rebase(
    content: &mut Value,
    synthetic: &HashSet<String>,
    page_fields: bool,
) -> Result<(), ExportError> {
    let Some(locks) = content.get("locks").and_then(Value::as_array) else {
        return Ok(());
    };
    if locks.is_empty() || synthetic.is_empty() {
        return Ok(());
    }
    let blocks = get(content, "blocks")
        .as_array()
        .ok_or_else(|| super::error("story lock owner has no block tree"))?;
    let current = text_fields::story_paragraphs(blocks)?;
    let mut original = text_fields::story_paragraphs(blocks)?;
    original.retain(|paragraph| !synthetic.contains(&paragraph.id));
    let mut absolute = 0usize;
    for paragraph in &mut original {
        paragraph.absolute = absolute;
        absolute = absolute
            .checked_add(paragraph.text.encode_utf16().count())
            .and_then(|offset| offset.checked_add(1))
            .ok_or_else(|| super::error("story lock coordinates exceed index capacity"))?;
    }
    let before = if page_fields {
        block_hosts::page_field_ranges(&original)?
    } else {
        Vec::new()
    };
    let after = if page_fields {
        block_hosts::page_field_ranges(&current)?
    } else {
        Vec::new()
    };
    let by_id = current
        .iter()
        .map(|paragraph| (paragraph.id.as_str(), paragraph))
        .collect::<HashMap<_, _>>();
    let map = |value: &Value, ending: bool| -> Result<usize, ExportError> {
        let input = value
            .as_u64()
            .filter(|offset| *offset <= 9_007_199_254_740_991)
            .and_then(|offset| usize::try_from(offset).ok())
            .ok_or_else(|| {
                super::error("legacy story lock offset must be a nonnegative safe integer")
            })?;
        let offset = block_hosts::display_offset(input, &before, ending)?;
        let paragraph = original
            .iter()
            .find(|paragraph| {
                offset >= paragraph.absolute
                    && offset <= paragraph.absolute + paragraph.text.encode_utf16().count()
            })
            .ok_or_else(|| super::error("legacy story lock has no original paragraph boundary"))?;
        let local = offset - paragraph.absolute;
        if slice_utf16(&paragraph.text, local, local).is_none() {
            return Err(super::error(
                "legacy story lock splits a UTF-16 surrogate pair",
            ));
        }
        let current = by_id
            .get(paragraph.id.as_str())
            .ok_or_else(|| super::error("native projection lost an authored lock paragraph"))?;
        input_offset(current.absolute + local, &after, ending)
    };
    let mut rebased = locks.clone();
    for lock in &mut rebased {
        if get(lock, "startOffset")
            .as_u64()
            .zip(get(lock, "endOffset").as_u64())
            .is_some_and(|(start, end)| end < start)
        {
            return Err(super::error(
                "legacy story lock input endpoints are reversed",
            ));
        }
        let start = map(get(lock, "startOffset"), false)?;
        let end = map(get(lock, "endOffset"), true)?;
        if end < start {
            return Err(super::error("legacy story lock endpoints are reversed"));
        }
        lock["startOffset"] = json!(start);
        lock["endOffset"] = json!(end);
    }
    content["locks"] = json!(rebased);
    Ok(())
}
