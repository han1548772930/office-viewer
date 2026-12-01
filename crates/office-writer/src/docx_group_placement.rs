//! Resolve an authored group to its one actual text-flow owner.
//!
//! Group commands already express every child's geometry in the same frame.
//! Their previous individual wrapping and positioning remain author data for
//! ungrouping; the root group's placement controls the composed Word drawing.

use serde_json::Value;

use crate::ExportError;

#[derive(Clone)]
pub(super) struct Placement {
    pub member_key: String,
    pub value: Value,
}

pub(super) fn resolve(
    group: &Value,
    members: &[(&str, &Value)],
) -> Result<Option<Placement>, ExportError> {
    let Some(placement) = group.get("placement") else {
        return Ok(None);
    };
    let anchor = placement
        .get("anchor")
        .filter(|anchor| anchor.is_object())
        .ok_or_else(|| super::super::invalid("Word drawing group has no actual text anchor"))?;
    for field in ["paragraphId", "runId"] {
        if !anchor
            .get(field)
            .and_then(Value::as_str)
            .is_some_and(|value| !value.is_empty())
        {
            return Err(super::super::invalid(
                "Word drawing group has an invalid text anchor",
            ));
        }
    }
    let host = placement.get("host");
    if group.get("host").is_some_and(|value| Some(value) != host) {
        return Err(super::super::invalid(
            "Word group placement and content hosts differ",
        ));
    }
    let mut selected = None;
    for (kind, author) in members {
        let member_placement = author
            .get("placement")
            .ok_or_else(|| super::super::invalid("Word group member has no content placement"))?;
        if member_placement.get("host") != host {
            return Err(super::super::invalid(
                "Word drawing group spans different content hosts",
            ));
        }
        let id = author
            .get("id")
            .and_then(Value::as_str)
            .ok_or_else(|| super::super::invalid("Word group member has no actual identity"))?;
        let member_anchor = member_placement.get("anchor");
        // Block pictures are still owned by their actual block. The editor names
        // that synthetic run `block:<id>`; the existing package author stores
        // the block ID directly. Inline pictures must keep their exact run ID.
        let block_picture_anchor = *kind == "image"
            && member_anchor.is_some_and(|member_anchor| {
                member_anchor.get("paragraphId").and_then(Value::as_str) == Some(id)
                    && member_anchor.get("runId").and_then(Value::as_str) == Some(id)
            })
            && anchor.get("paragraphId").and_then(Value::as_str) == Some(id)
            && anchor
                .get("runId")
                .and_then(Value::as_str)
                .and_then(|run| run.strip_prefix("block:"))
                == Some(id);
        if member_anchor == Some(anchor) || block_picture_anchor {
            if selected.replace(format!("{kind}:{id}")).is_some() {
                return Err(super::super::invalid(
                    "Word drawing group anchor has multiple owners",
                ));
            }
        }
    }
    let member_key = selected.ok_or_else(|| {
        super::super::invalid("Word drawing group anchor is not an actual member")
    })?;
    Ok(Some(Placement {
        member_key,
        value: placement.clone(),
    }))
}
