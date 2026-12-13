//! Canonical worksheet comment identities used by the normal mutation stream.
//! Older snapshots may omit `id` and `replies`; native Office data is not executed.

use std::collections::{BTreeMap, BTreeSet};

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

// Same directory and projection accounting as measureWorkbookCellThreads.
const MAX_BYTES: usize = 64 * 1024 * 1024;
const MAX_TEXT: usize = 32_767;

#[derive(Clone, Copy, PartialEq)]
enum PersonSource {
    Directory,
    Author,
    Mention,
}

#[derive(Default)]
pub(crate) struct WorkbookThreads<'a> {
    ids: BTreeSet<String>,
    people: BTreeMap<String, [Option<&'a str>; 3]>,
    bytes: usize,
}

impl<'a> WorkbookThreads<'a> {
    fn charge(&mut self, amount: usize) -> Result<()> {
        if amount > MAX_BYTES - self.bytes {
            return Err(ApiError::invalid(
                "Worksheet comments exceed the workbook budget.",
            ));
        }
        self.bytes += amount;
        Ok(())
    }

    /// Imported identities are file metadata. They neither grant access nor
    /// create local collaborators. Shares the budget with every sheet.
    pub(crate) fn from_workbook(model: &'a Value) -> Result<Self> {
        let mut budget = Self::default();
        let Some(directory) = model["metadata"].get("nativeThreadPeople") else {
            return Ok(budget);
        };
        let people = directory
            .as_array()
            .filter(|items| items.len() <= MAX_MESSAGES)
            .ok_or_else(|| ApiError::invalid("Invalid worksheet comment directory."))?;
        for person in people {
            budget.person(person, PersonSource::Directory)?;
        }
        Ok(budget)
    }

    fn person(&mut self, value: &'a Value, source: PersonSource) -> Result<()> {
        let attribute = |key: &str| -> Result<Option<&'a str>> {
            match value.get(key) {
                Some(Value::String(text)) if text.len() <= 4096 => Ok(Some(text)),
                None if key != "displayName" => Ok(None),
                _ => Err(ApiError::invalid(
                    "Invalid worksheet comment person attribute.",
                )),
            }
        };
        let identity = [
            attribute("displayName")?,
            attribute("userId")?,
            attribute("providerId")?,
        ];
        let size = 110
            + 38
            + identity
                .iter()
                .flatten()
                .map(|part| part.len())
                .sum::<usize>();
        if source != PersonSource::Directory {
            self.charge(size)?;
        }
        // Existing server snapshots can have a display-only author, never a display-only mention.
        if source == PersonSource::Author && value.get("id").is_none() {
            return Ok(());
        }
        let key = value["id"]
            .as_str()
            .and_then(guid)
            .ok_or_else(|| ApiError::invalid("A worksheet comment person needs a UUID."))?
            .to_ascii_lowercase();
        if let Some(previous) = self.people.get(&key) {
            if source == PersonSource::Directory {
                return Err(ApiError::invalid("Duplicate worksheet comment person."));
            }
            if *previous != identity {
                return Err(ApiError::invalid(
                    "Conflicting worksheet comment person identity.",
                ));
            }
        } else {
            if self.people.len() >= MAX_MESSAGES {
                return Err(ApiError::invalid("Too many worksheet comment people."));
            }
            self.charge(size)?;
            self.people.insert(key, identity);
        }
        Ok(())
    }

    fn message(&mut self, value: &'a Value) -> Result<&'a str> {
        let id = value["id"]
            .as_str()
            .and_then(guid)
            .ok_or_else(|| ApiError::invalid("A worksheet comment message needs a UUID."))?;
        if self.ids.len() >= MAX_MESSAGES || !self.ids.insert(id.to_ascii_lowercase()) {
            return Err(ApiError::invalid(
                "Duplicate or excessive worksheet comment messages.",
            ));
        }
        let text = value["text"]
            .as_str()
            .filter(|s| s.len() <= 3 * MAX_TEXT && s.encode_utf16().count() <= MAX_TEXT)
            .ok_or_else(|| ApiError::invalid("Invalid worksheet comment text."))?;
        self.charge(200 + text.len())?;
        self.person(&value["author"], PersonSource::Author)?;
        if let Some(mentions) = value.get("mentions") {
            let entries = mentions
                .as_array()
                .filter(|items| items.len() <= MAX_TEXT)
                .ok_or_else(|| ApiError::invalid("Invalid worksheet mention list."))?;
            // Build once per message. A mention may surround a pair, never split it.
            let mut boundaries = vec![true];
            for ch in text.chars() {
                if ch.len_utf16() == 2 {
                    boundaries.push(false);
                }
                boundaries.push(true);
            }
            let mut seen = BTreeSet::new();
            for entry in entries {
                let key = entry["id"]
                    .as_str()
                    .and_then(guid)
                    .ok_or_else(|| ApiError::invalid("Invalid worksheet mention UUID."))?;
                let range = entry["start"].as_u64().zip(entry["length"].as_u64());
                if !seen.insert(key.to_ascii_lowercase())
                    || !range.is_some_and(|(start, len)| {
                        len > 0
                            && start <= MAX_TEXT as u64
                            && len <= MAX_TEXT as u64
                            && boundaries.get(start as usize) == Some(&true)
                            && boundaries.get((start + len) as usize) == Some(&true)
                    })
                {
                    return Err(ApiError::invalid(
                        "Invalid worksheet mention identity or UTF-16 range.",
                    ));
                }
                self.charge(150)?;
                self.person(&entry["person"], PersonSource::Mention)?;
            }
        }
        Ok(id)
    }
}

/// Validate anchor, identity and bounded message collections before authorization and commit.
pub(crate) fn validate_sheet<'a>(
    sheet: &'a Value,
    messages: &mut WorkbookThreads<'a>,
) -> Result<()> {
    let Some(list) = sheet.get("cellThreads") else {
        return Ok(());
    };
    let threads = list
        .as_array()
        .ok_or_else(|| ApiError::invalid("Worksheet comments must be an array."))?;
    if threads.is_empty() {
        return Ok(());
    }
    if sheet["metadata"].get("officeChartSheet").is_some() {
        return Err(ApiError::invalid(
            "A chart sheet cannot host cell discussions.",
        ));
    }
    let mut anchors = BTreeSet::new();
    if let Some(notes) = sheet.get("cellNotes").and_then(Value::as_array) {
        for note in notes {
            if let Some(point) = note["row"].as_u64().zip(note["col"].as_u64()) {
                anchors.insert(point);
            }
        }
    }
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
        let root_id = messages.message(&thread["root"])?;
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
                messages.message(reply)?;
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

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;

    #[test]
    fn shared_directory_counts_each_reference_and_rejects_one_extra_byte() {
        let person = json!({"id":"{ABC00000-0000-0000-0000-000000000001}","displayName":"张"});
        let first = json!({"id":"00000000-0000-0000-0000-000000000001","author":person,"text":"😀!",
          "mentions":[{"id":"00000000-0000-0000-0000-000000000003","person":person,"start":0,"length":2}]});
        let mut second =
            json!({"id":"00000000-0000-0000-0000-000000000002","author":person,"text":"!!"});
        second["author"]["id"] = json!("abc00000-0000-0000-0000-000000000001");
        let mut budget = WorkbookThreads::default();
        budget.message(&first).unwrap();
        budget.message(&second).unwrap();
        assert_eq!(budget.bytes, 4 * (148 + 3) + 2 * 200 + 150 + 7);
        assert_eq!(budget.people.len(), 1);
        budget.charge(MAX_BYTES - budget.bytes).unwrap();
        assert!(budget.charge(1).is_err());
    }

    #[test]
    fn native_directory_is_charged_once_and_checked_against_all_authors() {
        let person = json!({"id":"{ABC00000-0000-0000-0000-000000000001}","displayName":"张"});
        let alias = json!({"id":"abc00000-0000-0000-0000-000000000001","displayName":"张"});
        let workbook = json!({"kind":"workbook", "id":"book", "metadata":{"nativeThreadPeople":[person]},
            "sheets":[{"id":"sheet", "cells":{}}]});
        let mut budget = WorkbookThreads::from_workbook(&workbook).unwrap();
        assert_eq!(budget.bytes, 151);
        budget.person(&alias, PersonSource::Author).unwrap();
        assert_eq!(budget.bytes, 302);
        assert_eq!(budget.people.len(), 1);
        let mut duplicate = workbook.clone();
        duplicate["metadata"]["nativeThreadPeople"] = json!([person, alias]);
        assert!(mutations::validate(&duplicate, "book", MAX_BYTES).is_err());
        let mut conflicting = workbook.clone();
        conflicting["sheets"][0]["cellThreads"] = json!([{"row":0,"col":0,"resolved":false,"root":{
            "id":"00000000-0000-0000-0000-000000000002", "text":"ok", "author":alias}}]);
        mutations::validate(&conflicting, "book", MAX_BYTES).unwrap();
        conflicting["metadata"]["nativeThreadPeople"][0]["displayName"] = json!("another");
        assert!(mutations::validate(&conflicting, "book", MAX_BYTES).is_err());
    }

    #[test]
    fn duplicate_mentions_and_native_anchor_collisions_are_rejected() {
        let person = json!({"id":"00000000-0000-0000-0000-000000000003","displayName":"A"});
        let mention = json!({"id":"00000000-0000-0000-0000-000000000004","person":person,"start":0,"length":2});
        let mut sheet = json!({"cellThreads":[{"row":0,"col":4,"resolved":false,"root":{
           "id":"00000000-0000-0000-0000-000000000001","author":person,"text":"😀","mentions":[mention,mention]}}]});
        let valid = |sheet: &Value| validate_sheet(sheet, &mut WorkbookThreads::default()).is_ok();
        assert!(!valid(&sheet));
        sheet["cellThreads"][0]["root"]["mentions"] = json!([mention]);
        assert!(valid(&sheet));
        sheet["cellNotes"] = json!([{"row":0,"col":4}]);
        assert!(!valid(&sheet));
        sheet["cellNotes"] = json!([]);
        sheet["metadata"] = json!({"officeChartSheet":{}});
        assert!(!valid(&sheet));
    }
}
