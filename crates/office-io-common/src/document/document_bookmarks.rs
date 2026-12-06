//! Word bookmark endpoints are read from the current native story. The sidecar
//! retains public identities, aliases and properties, never an old text range.
use std::collections::BTreeSet;
use serde::{Deserialize, Serialize};
use serde_json::Value;
use crate::chart_xml;

pub const BOOKMARK_SOURCE_PART: &str = "customXml/office-bookmarks.xml";
pub const BOOKMARK_SOURCE_NAMESPACE: &str = "urn:office-studio:document-bookmarks:1";
pub const INTERNAL_BOOKMARK_NAMESPACE: &str = "urn:office-studio:internal-bookmarks:1";
pub const MAX_BOOKMARK_COUNT: usize = 100_000;
pub const MAX_BOOKMARK_SOURCE_BYTES: usize = 16 * 1024 * 1024;

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct BookmarkSourceEntry {
    pub id: String,
    pub name: String,
    pub native_name: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub metadata: Option<Value>,
}

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct NativeBookmarkEndpoint {
    pub block_id: String,
    pub offset: usize,
    pub note_reference_count: usize,
}

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct NativeDocumentBookmark {
    pub id: String,
    pub name: String,
    pub part_name: String,
    pub story: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub note_id: Option<i64>,
    pub native_id: String,
    pub native_name: String,
    pub start: NativeBookmarkEndpoint,
    pub end: NativeBookmarkEndpoint,
    pub start_xml: String,
    pub end_xml: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub metadata: Option<Value>,
}

pub fn valid_identity(value: &str) -> bool {
    !value.is_empty() && value.trim() == value && value.encode_utf16().count() <= 256
        && !value.chars().any(|value| value.is_control())
}

pub fn valid_native_name(value: &str) -> bool {
    value.encode_utf16().count() <= 40 && value.chars().next().is_some_and(|value| value.is_alphabetic() || value == '_')
        && value.chars().all(|value| value.is_alphanumeric() || value == '_')
}

/// Native numeric identities are strings, never JavaScript numbers. Normalize
/// decimal spelling without rounding large IDs or narrowing signed sources.
pub fn normalize_native_id(value: &str) -> Option<String> {
    if value.len() > 128 { return None; }
    let (negative, digits) = value.strip_prefix('-').map(|value|(true,value))
        .or_else(||value.strip_prefix('+').map(|value|(false,value))).unwrap_or((false,value));
    if digits.is_empty() || !digits.bytes().all(|byte|byte.is_ascii_digit()) { return None; }
    let digits=digits.trim_start_matches('0');
    if digits.is_empty() { return Some("0".into()); }
    Some(if negative {format!("-{digits}")}else{digits.into()})
}

pub fn validate_source_entries(entries: &[BookmarkSourceEntry]) -> Result<(), String> {
    if entries.len() > MAX_BOOKMARK_COUNT { return Err("DOCX_BOOKMARK_RESOURCE_LIMIT: more than 100000 bookmarks".into()); }
    let mut ids = BTreeSet::new(); let mut names = BTreeSet::new(); let mut bytes = 0usize;
    for entry in entries {
        if !valid_identity(&entry.id) || !valid_identity(&entry.name) || !valid_native_name(&entry.native_name)
            || !ids.insert(&entry.id) || !names.insert(entry.native_name.to_lowercase())
            || entry.metadata.as_ref().is_some_and(|value| !value.is_object()) {
            return Err("DOCX_BOOKMARK_SOURCE_INVALID: invalid or duplicate identity/native name".into());
        }
        bytes = bytes.checked_add(serde_json::to_vec(entry).map_err(|error| error.to_string())?.len())
            .filter(|bytes| *bytes <= MAX_BOOKMARK_SOURCE_BYTES).ok_or("DOCX_BOOKMARK_RESOURCE_LIMIT: properties exceed 16 MiB")?;
    }
    Ok(())
}

pub fn read_source_xml(xml: &str) -> Result<Vec<BookmarkSourceEntry>, String> {
    if xml.len() > MAX_BOOKMARK_SOURCE_BYTES {
        return Err("DOCX_BOOKMARK_RESOURCE_LIMIT: source XML exceeds 16 MiB".into());
    }
    let root = chart_xml::parse(xml)?;
    if root.name != "bookmarks" || root.namespace.as_deref() != Some(BOOKMARK_SOURCE_NAMESPACE)
        || root.attrs.get("version").map(String::as_str) != Some("1") {
        return Err("DOCX_BOOKMARK_SOURCE_INVALID: unexpected source namespace/root/version".into());
    }
    let mut entries = Vec::new();
    for node in &root.children {
        if node.name != "bookmark" || node.namespace != root.namespace || !node.children.is_empty() {
            return Err("DOCX_BOOKMARK_SOURCE_INVALID: unexpected source entry".into());
        }
        entries.push(serde_json::from_str(&node.text).map_err(|error| format!("DOCX_BOOKMARK_SOURCE_INVALID: {error}"))?);
    }
    validate_source_entries(&entries)?;
    Ok(entries)
}

pub fn write_source_xml(entries: &[BookmarkSourceEntry]) -> Result<String, String> {
    validate_source_entries(entries)?;
    let mut body = String::new();
    for entry in entries {
        body.push_str("<bookmark>");
        body.push_str(&quick_xml::escape::escape(&crate::xml_json::text(entry).map_err(|error| error.to_string())?));
        body.push_str("</bookmark>");
    }
    let xml = format!("<?xml version=\"1.0\" encoding=\"UTF-8\"?><bookmarks xmlns=\"{BOOKMARK_SOURCE_NAMESPACE}\" version=\"1\">{body}</bookmarks>");
    if xml.len() > MAX_BOOKMARK_SOURCE_BYTES {
        return Err("DOCX_BOOKMARK_RESOURCE_LIMIT: escaped source XML exceeds 16 MiB".into());
    }
    Ok(xml)
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn aliases_are_property_only_and_remain_exact_unicode_strings() {
        let entries = vec![BookmarkSourceEntry { id: "id-α".into(), name: "作者-书签".into(), native_name: "office_bookmark_v1_00000001".into(), metadata: Some(serde_json::json!({"nameContract":"univer"})) }];
        let xml = write_source_xml(&entries).unwrap();
        let read = read_source_xml(&xml).unwrap();
        assert_eq!(read[0].id, entries[0].id); assert_eq!(read[0].name, entries[0].name);
        assert!(!xml.contains("startOffset")); assert!(!xml.contains("blockId"));
        assert!(read_source_xml(&xml.replace(BOOKMARK_SOURCE_NAMESPACE, "urn:other")).is_err());
        let invalid = serde_json::json!({"id":"id", "name":"alias", "nativeName":"Bookmark", "start":{"blockId":"stale","offset":0}});
        let invalid = format!("<bookmarks xmlns=\"{BOOKMARK_SOURCE_NAMESPACE}\" version=\"1\"><bookmark>{}</bookmark></bookmarks>", quick_xml::escape::escape(&invalid.to_string()));
        assert!(read_source_xml(&invalid).is_err());
    }
    #[test]
    fn native_names_are_unique_even_when_public_aliases_are_repeated() {
        let first = BookmarkSourceEntry { id: "first".into(), name: "alias".into(), native_name: "A".into(), metadata: None };
        let mut second = first.clone(); second.id = "second".into(); second.native_name = "B".into();
        assert!(validate_source_entries(&[first.clone(), second.clone()]).is_ok());
        second.native_name = "a".into(); assert!(validate_source_entries(&[first, second]).is_err());
    }
}
