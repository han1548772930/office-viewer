//! Confirm authored document protection at the server's content boundary.
//! Mode behavior follows ONLYOFFICE web-apps f79972a400c3a696490094961772d1f86fac1b82,
//! apps/documenteditor/main/app/controller/DocProtection.js, applyRestrictions.

use serde_json::{Map, Value};

use crate::error::{ApiError, Result};

const PROTECTION: &str = "documentReviewProtection";
const REVISIONS: &str = "documentRevisions";
const REVIEW_COLLECTIONS: &[&str] = &[
    "changes",
    "paragraphFormats",
    "notes",
    "noteDeletions",
    "noteMoves",
    "bodyMarkers",
];

#[derive(PartialEq, Eq)]
enum Mode {
    ReadOnly,
    Comments,
    Forms,
    TrackedChanges,
}

fn settings(model: &Value) -> Result<Option<&Map<String, Value>>> {
    let Some(value) = model
        .get("metadata")
        .and_then(|value| value.get(PROTECTION))
    else {
        return Ok(None);
    };
    let settings = value.as_object().ok_or_else(invalid_settings)?;
    for (key, value) in settings {
        let Some(value) = value.as_str().filter(|value| value.len() <= 4096) else {
            return Err(invalid_settings());
        };
        if matches!(key.as_str(), "enforcement" | "formatting")
            && !matches!(value, "1" | "true" | "on" | "0" | "false" | "off")
        {
            return Err(invalid_settings());
        }
    }
    Ok(Some(settings))
}

fn invalid_settings() -> ApiError {
    ApiError::invalid("Invalid native document editing protection settings.")
}

fn locked() -> ApiError {
    ApiError::new(
        403,
        "DOCUMENT_PROTECTED",
        "Native document editing protection prevents this change.",
    )
}

fn mode(settings: Option<&Map<String, Value>>) -> Option<Mode> {
    let settings = settings?;
    let field = |key: &str| settings.get(key).and_then(Value::as_str);
    if matches!(field("enforcement"), Some("0" | "false" | "off")) {
        return None;
    }
    Some(match field("edit") {
        Some("trackedChanges") => Mode::TrackedChanges,
        Some("comments") => Mode::Comments,
        Some("forms") => Mode::Forms,
        Some("none") | None if !matches!(field("formatting"), Some("1" | "true" | "on")) => {
            return None;
        }
        _ => Mode::ReadOnly,
    })
}

fn credential_present(settings: &Map<String, Value>) -> bool {
    settings
        .keys()
        .any(|key| !matches!(key.as_str(), "edit" | "enforcement" | "formatting"))
}

fn equivalent_fields(
    before: Option<&Map<String, Value>>,
    after: Option<&Map<String, Value>>,
    ignore: impl Fn(&str) -> bool,
) -> bool {
    let count = |fields: Option<&Map<String, Value>>| {
        fields
            .into_iter()
            .flatten()
            .filter(|(key, _)| !ignore(key))
            .count()
    };
    count(before) == count(after)
        && before.into_iter().flatten().all(|(key, value)| {
            ignore(key) || after.and_then(|fields| fields.get(key)) == Some(value)
        })
}

fn equivalent_content(
    before: &Value,
    after: &Value,
    ignore: impl Fn(&str) -> bool,
    ignore_metadata: impl Fn(&str) -> bool,
) -> bool {
    equivalent_fields(before.as_object(), after.as_object(), |key| {
        matches!(key, "metadata" | "modified") || ignore(key)
    }) && equivalent_fields(
        before["metadata"].as_object(),
        after["metadata"].as_object(),
        |key| key == "documentZoomRatio" || ignore_metadata(key),
    )
}

fn has_review_activity(before: &Value, after: &Value, user: &str) -> bool {
    let old = &before["metadata"][REVISIONS];
    let new = &after["metadata"][REVISIONS];
    let tracking = |state: &Value| state["tracking"].as_bool().unwrap_or_default();
    if tracking(old) != tracking(new)
        || !new.is_null() && (new["version"] != 1 || !new["tracking"].is_boolean())
    {
        return false;
    }
    let mut changed = false;
    for collection in REVIEW_COLLECTIONS {
        let old = &old[*collection];
        let new = &new[*collection];
        if !(old.is_array() || old.is_null()) || !(new.is_array() || new.is_null()) {
            return false;
        }
        if old == new
            || old.is_null() && new.as_array().is_some_and(Vec::is_empty)
            || new.is_null() && old.as_array().is_some_and(Vec::is_empty)
        {
            continue;
        }
        changed = true;
        let mut previous = std::collections::BTreeMap::new();
        for value in old.as_array().into_iter().flatten() {
            let Some(id) = value["id"].as_str() else {
                return false;
            };
            if previous.insert(id, value).is_some() {
                return false;
            }
        }
        let mut seen = std::collections::BTreeSet::new();
        for value in new.as_array().into_iter().flatten() {
            let Some(id) = value["id"].as_str().filter(|id| !id.is_empty()) else {
                return false;
            };
            let author = value["authorId"]
                .as_str()
                .or_else(|| value["author"].as_str());
            if !seen.insert(id)
                || previous.get(id).map_or(author != Some(user), |old| {
                    old["authorId"] != value["authorId"] || old["author"] != value["author"]
                })
            {
                return false;
            }
        }
        if previous.into_iter().any(|(id, value)| {
            !seen.contains(id)
                && value["authorId"]
                    .as_str()
                    .or_else(|| value["author"].as_str())
                    != Some(user)
        }) {
            // A normal typed edit may rebase an earlier mark but cannot decide another author's revision.
            return false;
        }
    }
    changed
}

/// Returns whether the caller must have unit Manage permission to publish a
/// protection-only settings transition. Neither a client label nor a session
/// preference is an authorization for native content edits.
pub(super) fn changeset(
    before: &Value,
    after: &Value,
    user: &str,
    isolated_signature: bool,
) -> Result<bool> {
    if before["kind"] != "document" {
        return Ok(false);
    }
    let previous = settings(before)?;
    let next = settings(after)?;
    let previous_mode = mode(previous);
    if previous != next {
        if !equivalent_content(before, after, |_| false, |key| key == PROTECTION) {
            return Err(locked());
        }
        if previous_mode.is_some() {
            if previous.is_some_and(credential_present) {
                return Err(ApiError::new(
                    403,
                    "DOCUMENT_PROTECTION_PASSWORD_REQUIRED",
                    "Changing password-protected settings requires server verification.",
                ));
            }
            if mode(next).is_some() {
                return Err(locked());
            }
        }
        return Ok(true);
    }
    let signature = |key: &str| isolated_signature && key == "nativeSignature";
    match previous_mode {
        Some(Mode::ReadOnly) if !equivalent_content(before, after, signature, |_| false) => {
            Err(locked())
        }
        Some(Mode::Comments)
            if !equivalent_content(
                before,
                after,
                |key| key == "comments" || signature(key),
                |_| false,
            ) =>
        {
            Err(locked())
        }
        Some(Mode::TrackedChanges) => {
            let reviewed_body = |key: &str| {
                matches!(
                    key,
                    "blocks" | "footnotes" | "endnotes" | "sectionHeaderFooters" | "wordCount"
                )
            };
            let other_activity = |key: &str| {
                matches!(key, "name" | "comments" | "permissionRules") || signature(key)
            };
            let revision = |key: &str| key == REVISIONS;
            if !equivalent_content(
                before,
                after,
                |key| reviewed_body(key) || other_activity(key),
                revision,
            ) || !equivalent_content(before, after, other_activity, |_| false)
                && !has_review_activity(before, after, user)
            {
                return Err(locked());
            }
            Ok(false)
        }
        _ => Ok(false),
    }
}

/// Historical snapshots cannot supply a fresh edit or change native settings.
pub(super) fn restore(current: &Value, source: &Value) -> Result<()> {
    if current["kind"] != "document" {
        return Ok(());
    }
    let previous = settings(current)?;
    if previous != settings(source)?
        || mode(previous).is_some() && !equivalent_content(current, source, |_| false, |_| false)
    {
        return Err(locked());
    }
    Ok(())
}

pub(super) fn authorize_comment(model: &Value) -> Result<()> {
    if model["kind"] == "document"
        && matches!(mode(settings(model)?), Some(Mode::ReadOnly | Mode::Forms))
    {
        return Err(locked());
    }
    Ok(())
}
