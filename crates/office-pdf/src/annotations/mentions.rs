//! Optional mention ranges accompany ordinary, fully readable PDF Contents.
use lopdf::{Dictionary, Document, Object, dictionary};
use serde::{Deserialize, Serialize};

use super::annotation::read_string;

const KEY: &[u8] = b"OfficeViewerMentions";
const MAX_MENTIONS: usize = 64;

/// UTF-16 position and display text. An imported author name does not establish identity.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct PdfAnnotationMention {
    pub start: usize,
    pub label: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub user_id: Option<String>,
}

fn valid_field(text: &str, limit: usize) -> bool {
    text.len() <= limit && !text.trim().is_empty()
        && !text.chars().any(|ch| ch.is_control() || matches!(ch, '\u{2028}' | '\u{2029}'))
}

pub(super) fn valid(content: &str, items: &[PdfAnnotationMention]) -> bool {
    if items.len() > MAX_MENTIONS { return false; }
    let mut cursor = 0;
    let mut units = content.encode_utf16();
    for item in items {
        if item.start < cursor || item.start > content.len() || !valid_field(&item.label, 1024)
            || !item.label.strip_prefix('@').is_some_and(|name| !name.trim().is_empty())
            || item.user_id.as_deref().is_some_and(|id| !valid_field(id, 256))
        {
            return false;
        }
        if units.by_ref().take(item.start - cursor).count() != item.start - cursor { return false; }
        cursor = item.start;
        for unit in item.label.encode_utf16() {
            if units.next() != Some(unit) { return false; }
            cursor += 1;
        }
    }
    true
}

pub(super) fn cost(items: &[PdfAnnotationMention]) -> usize {
    items.iter().map(|item| item.label.len() + item.user_id.as_ref().map_or(0, String::len)).sum()
}

/// Discard stale extension data when an external editor has replaced Contents.
pub(super) fn read(document: &Document, owner: &Dictionary, content: &str) -> Option<Vec<PdfAnnotationMention>> {
    let raw = owner.get_deref(KEY, document).ok()?.as_array().ok()?;
    if raw.is_empty() || raw.len() > MAX_MENTIONS { return None; }
    let mut items = Vec::with_capacity(raw.len());
    for entry in raw {
        let record = entry.as_dict().ok()?;
        let start = usize::try_from(record.get(b"Start").ok()?.as_i64().ok()?).ok()?;
        let label = read_string(document, record, b"Label", 1024).ok()?;
        let user_id = if record.has(b"UserID") {
            Some(read_string(document, record, b"UserID", 256).ok()?)
        } else { None };
        items.push(PdfAnnotationMention { start, label, user_id });
    }
    valid(content, &items).then_some(items)
}

pub(super) fn write(owner: &mut Dictionary, items: &[PdfAnnotationMention]) {
    if items.is_empty() {
        owner.remove(KEY);
        return;
    }
    let mut records = Vec::with_capacity(items.len());
    for item in items {
        let mut record = dictionary! { "Start" => item.start as i64, "Label" => lopdf::text_string(&item.label) };
        if let Some(id) = &item.user_id { record.set("UserID", lopdf::text_string(id)); }
        records.push(Object::Dictionary(record));
    }
    owner.set(KEY, Object::Array(records));
}

#[cfg(test)]
mod tests {
    use super::{PdfAnnotationMention, read, valid, write};
    use lopdf::{Dictionary, Document};

    #[test]
    fn ranges_use_utf16_and_fail_closed_on_stale_or_overlapping_labels() {
        let item = PdfAnnotationMention { start: 3, label: "@小林".into(), user_id: Some("u42".into()) };
        let text = "😀 @小林 请复核";
        assert!(valid(text, std::slice::from_ref(&item)), "one emoji takes two UTF-16 units");
        assert!(!valid(text, &[item.clone(), item.clone()]), "reject overlap");
        let mut record = Dictionary::new();
        write(&mut record, std::slice::from_ref(&item));
        assert_eq!(read(&Document::new(), &record, text), Some(vec![item]));
        assert_eq!(read(&Document::new(), &record, "😀 @小王 请复核"), None);
        write(&mut record, &[]);
        assert_eq!(read(&Document::new(), &record, text), None);
    }
}
