//! Signed Office content is immutable until a separate source-removal commit.
//! This is the server counterpart of officeSignatureAuthorData. Cryptographic
//! verification remains in the frontend IO pipeline; this module never labels
//! an uploaded certificate or package trusted.

use crate::error::{ApiError, Result};
use serde_json::Value;

#[derive(Clone, Copy)]
enum Location {
    Root,
    Sheets,
    Sheet,
    Cells,
    Cell,
    DocumentMetadata,
    Other,
}

fn signed(model: &Value) -> bool {
    model.get("nativeSignature").is_some_and(|source| {
        ["partNames", "graphErrors"].iter().any(|field| {
            source
                .get(field)
                .is_some_and(|values| values.as_array().is_none_or(|values| !values.is_empty()))
        })
    })
}

fn ignored(key: &str, value: &Value, owner: &Value, location: Location, document: bool) -> bool {
    match location {
        Location::Root => {
            matches!(
                key,
                "nativeSignature"
                    | "id"
                    | "name"
                    | "modified"
                    | "diagnostics"
                    | "wordCount"
                    | "activeSheetId"
            ) || document
                && key == "metadata"
                && value
                    .as_object()
                    .is_some_and(|fields| fields.keys().all(|key| key == "documentZoomRatio"))
        }
        Location::DocumentMetadata => key == "documentZoomRatio",
        Location::Sheet => key == "cellThreads" && value.as_array().is_some_and(Vec::is_empty),
        Location::Cell => {
            owner
                .get("formula")
                .and_then(Value::as_str)
                .is_some_and(|formula| !formula.is_empty())
                && matches!(key, "value" | "display" | "cachedDataType" | "dataType")
        }
        _ => false,
    }
}

/// Bounded comparison preserves all author XML, unknown metadata and policies.
pub(crate) fn author_equivalent(before: &Value, after: &Value) -> Result<bool> {
    let document = before.get("kind").and_then(Value::as_str) == Some("document");
    let mut pending = vec![(before, after, Location::Root, 0usize)];
    let mut visited = 0usize;
    while let Some((old, next, location, depth)) = pending.pop() {
        visited += 1;
        if depth > 128 || visited > 2_000_000 {
            return Err(ApiError::new(
                413,
                "RESOURCE_LIMIT",
                "Signature comparison exceeded its structural budget.",
            ));
        }
        match (old, next) {
            (Value::Object(left), Value::Object(right)) => {
                if left
                    .iter()
                    .filter(|(key, value)| !ignored(key, value, old, location, document))
                    .count()
                    != right
                        .iter()
                        .filter(|(key, value)| !ignored(key, value, next, location, document))
                        .count()
                {
                    return Ok(false);
                }
                for (key, value) in left {
                    if ignored(key, value, old, location, document) {
                        continue;
                    }
                    let Some(candidate) = right.get(key) else {
                        return Ok(false);
                    };
                    let child = match (location, key.as_str()) {
                        (Location::Root, "sheets") => Location::Sheets,
                        (Location::Root, "metadata") if document => Location::DocumentMetadata,
                        (Location::Sheet, "cells") => Location::Cells,
                        (Location::Cells, _) => Location::Cell,
                        _ => Location::Other,
                    };
                    pending.push((value, candidate, child, depth + 1));
                }
            }
            (Value::Array(left), Value::Array(right)) => {
                if left.len() != right.len() {
                    return Ok(false);
                }
                let child = if matches!(location, Location::Sheets) {
                    Location::Sheet
                } else {
                    Location::Other
                };
                for (value, candidate) in left.iter().zip(right) {
                    pending.push((value, candidate, child, depth + 1));
                }
            }
            _ if old != next => return Ok(false),
            _ => {}
        }
    }
    Ok(true)
}

/// Returns whether this isolated signature transition also needs Manage ACL.
pub(crate) fn transition(before: &Value, after: &Value) -> Result<bool> {
    if !signed(before) && !signed(after) {
        return Ok(false);
    }
    if !author_equivalent(before, after)? {
        return Err(ApiError::new(
            403,
            "SIGNATURE_CONTENT_LOCKED",
            "Remove Office signatures in a separate transaction before editing author content.",
        ));
    }
    Ok(before.get("nativeSignature") != after.get("nativeSignature"))
}

/// Historical restoration replaces the complete persisted package/model pair.
/// The caller must load `after` from snapshots and require View, Restore and
/// Edit itself; ordinary client mutations must continue to use `transition`.
pub(crate) fn restore_requires_manage(before: &Value, after: &Value) -> Result<bool> {
    if !signed(before) && !signed(after) {
        return Ok(false);
    }
    Ok(
        before.get("nativeSignature") != after.get("nativeSignature")
            || !author_equivalent(before, after)?,
    )
}

#[cfg(test)]
#[path = "signature_permissions_tests.rs"]
mod tests;
