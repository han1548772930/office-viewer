//! Canonical worksheet comment identities used by the normal mutation stream.
//! Older snapshots may omit `id` and `replies`; native Office data is not executed.

use std::collections::BTreeSet;

use serde_json::Value;

use crate::{
    error::{ApiError, Result},
    mutations,
    protocol::{Mutation, Segment},
};

const MAX_MESSAGES: usize = 100_000;

fn uuid(value: &str) -> bool {
    value.len() == 36
        && value.bytes().enumerate().all(|(index, byte)| {
            if matches!(index, 8 | 13 | 18 | 23) {
                byte == b'-'
            } else {
                byte.is_ascii_hexdigit()
            }
        })
}

fn guid(value: &str) -> Option<&str> {
    let plain = value
        .strip_prefix('{')
        .and_then(|inner| inner.strip_suffix('}'))
        .unwrap_or(value);
    uuid(plain).then_some(plain)
}

/// Supply stable owners to pre-existing snapshots without rewriting history revisions.
pub(crate) fn identify(model: &mut Value) {
    if model["kind"] != "workbook" {
        return;
    }
    let Some(sheets) = model.get_mut("sheets").and_then(Value::as_array_mut) else {
        return;
    };
    for sheet in sheets {
        let Some(sheet) = sheet.as_object_mut() else {
            continue;
        };
        let list = sheet
            .entry("cellThreads")
            .or_insert_with(|| Value::Array(Vec::new()));
        let Some(list) = list.as_array_mut() else {
            continue;
        };
        for thread in list.iter_mut() {
            let owner = thread["root"]["id"]
                .as_str()
                .and_then(guid)
                .map(|id| format!("sheet-thread:{}", id.to_ascii_lowercase()));
            if let Some(owner) = owner
                && let Some(thread) = thread.as_object_mut()
            {
                thread.entry("id").or_insert_with(|| Value::String(owner));
                if let Some(root) = thread.get_mut("root") {
                    office_message_id(root);
                }
                if let Some(replies) = thread
                    .entry("replies")
                    .or_insert_with(|| Value::Array(Vec::new()))
                    .as_array_mut()
                {
                    for reply in replies {
                        office_message_id(reply);
                    }
                }
            }
        }
        list.sort_by(|left, right| left["id"].as_str().cmp(&right["id"].as_str()));
    }
}

fn office_message_id(message: &mut Value) {
    if let Some(id) = message["id"].as_str()
        && let Some(plain) = guid(id)
        && (id.len() != 38 || plain.bytes().any(|byte| byte.is_ascii_lowercase()))
    {
        message["id"] = Value::String(format!("{{{}}}", plain.to_ascii_uppercase()));
    }
}

fn message<'a>(value: &'a Value, messages: &mut BTreeSet<String>) -> Result<&'a str> {
    let id = value
        .get("id")
        .and_then(Value::as_str)
        .and_then(guid)
        .ok_or_else(|| ApiError::invalid("A worksheet comment message needs a UUID."))?;
    if !messages.insert(id.to_ascii_lowercase()) || messages.len() > MAX_MESSAGES {
        return Err(ApiError::invalid(
            "Worksheet comment message identities are duplicated or over budget.",
        ));
    }
    if value.get("author").and_then(Value::as_object).is_none()
        || !value
            .get("text")
            .and_then(Value::as_str)
            .is_some_and(|text| text.encode_utf16().count() <= 32_767)
    {
        return Err(ApiError::invalid(
            "Invalid worksheet comment author or text.",
        ));
    }
    Ok(id)
}

/// Validate anchor, identity and bounded message collections before authorization and commit.
pub(crate) fn validate_sheet(sheet: &Value, messages: &mut BTreeSet<String>) -> Result<()> {
    let Some(list) = sheet.get("cellThreads") else {
        return Ok(());
    };
    let threads = list
        .as_array()
        .ok_or_else(|| ApiError::invalid("Worksheet comments must be an array."))?;
    let mut anchors = BTreeSet::new();
    for thread in threads {
        let anchor = thread
            .get("row")
            .and_then(Value::as_u64)
            .zip(thread.get("col").and_then(Value::as_u64))
            .filter(|&(row, col)| row < 1_048_576 && col < 16_384)
            .ok_or_else(|| ApiError::invalid("Invalid worksheet comment anchor."))?;
        if !anchors.insert(anchor) || thread.get("resolved").and_then(Value::as_bool).is_none() {
            return Err(ApiError::invalid(
                "Duplicate or malformed worksheet comment.",
            ));
        }
        let root_id = message(&thread["root"], messages)?;
        if let Some(owner) = thread.get("id")
            && owner
                .as_str()
                .and_then(|id| id.strip_prefix("sheet-thread:"))
                != Some(root_id.to_ascii_lowercase().as_str())
        {
            return Err(ApiError::invalid(
                "Worksheet comment identity does not match its root.",
            ));
        }
        if let Some(replies) = thread.get("replies") {
            let replies = replies
                .as_array()
                .ok_or_else(|| ApiError::invalid("Worksheet replies must be an array."))?;
            for reply in replies {
                message(reply, messages)?;
            }
        }
    }
    Ok(())
}

/// Comment rights never authorize a structural change, including moving a
/// thread, changing its anchor, or changing a cell in the same transaction.
pub(crate) fn direct_comment(mutation: &Mutation) -> bool {
    use Segment::{Id, Key};
    let [Key(sheets), Id(_), Key(threads), rest @ ..] = mutations::path(mutation).as_slice() else {
        return false;
    };
    if sheets != "sheets" || threads != "cellThreads" {
        return false;
    }
    match (mutation, rest) {
        (Mutation::Insert { .. }, []) | (Mutation::Remove { .. }, [Id(_)]) => true,
        (Mutation::Set { .. }, [Id(_), Key(field)]) => field == "resolved",
        (Mutation::Insert { .. }, [Id(_), Key(field)])
        | (Mutation::Remove { .. }, [Id(_), Key(field), Id(_)]) => field == "replies",
        (_, [Id(_), Key(root), tail @ ..]) if root == "root" => message_body(mutation, tail),
        (_, [Id(_), Key(replies), Id(_), tail @ ..]) if replies == "replies" => {
            message_body(mutation, tail)
        }
        _ => false,
    }
}

/// Changes to thread content require honoring an explicit Comment denial even
/// when the client also writes a cell. Structural anchor remaps remain edits.
pub(crate) fn writes_comment_content(mutation: &Mutation) -> bool {
    use Segment::{Id, Key};
    let path = mutations::path(mutation);
    let [Key(sheets), Id(_), Key(threads), rest @ ..] = path.as_slice() else {
        return false;
    };
    if sheets != "sheets" || threads != "cellThreads" {
        return false;
    }
    match (mutation, rest) {
        (Mutation::Set { .. }, [Id(_), Key(field)]) if matches!(field.as_str(), "row" | "col") => {
            false
        }
        (Mutation::Move { from_path, .. }, [])
            if from_path.as_ref().is_none_or(|from| from == path) =>
        {
            false
        }
        _ => true,
    }
}

fn message_body(mutation: &Mutation, path: &[Segment]) -> bool {
    use Segment::Key;
    match path {
        [Key(field)] if field == "text" => {
            matches!(mutation, Mutation::Text { .. } | Mutation::Set { .. })
        }
        [Key(field), ..] if field == "mentions" => !matches!(mutation, Mutation::Move { .. }),
        _ => false,
    }
}

fn authored_by(message: &Value, user: &str) -> bool {
    message["author"]["providerId"] == "OfficeViewer" && message["author"]["userId"] == user
}

/// An independent Comment grant cannot impersonate a workbook or service user.
pub(crate) fn assert_comment_author(
    before: &Value,
    after: &Value,
    mutation: &Mutation,
    user: &str,
) -> Result<()> {
    use Segment::{Id, Key};
    let path = mutations::path(mutation);
    // An earlier insertion in the same atomic changeset is independently checked.
    let author_at = |end| -> Result<bool> {
        let path = &path[..end];
        Ok(authored_by(
            mutations::read(before, path).or_else(|_| mutations::read(after, path))?,
            user,
        ))
    };
    let allowed = match (mutation, path.get(3..)) {
        (Mutation::Insert { value, .. }, Some([])) => {
            authored_by(&value["root"], user)
                && value["replies"]
                    .as_array()
                    .is_none_or(|replies| replies.is_empty())
                && value["resolved"] == false
        }
        (Mutation::Insert { value, .. }, Some([Id(_), Key(field)])) if field == "replies" => {
            authored_by(value, user)
        }
        (_, Some([Id(_), Key(field), _, ..])) if field == "root" => author_at(5)?,
        (_, Some([Id(_), Key(field), Id(_), _, ..])) if field == "replies" => author_at(6)?,
        _ => true,
    };
    if allowed {
        Ok(())
    } else {
        Err(ApiError::forbidden())
    }
}
