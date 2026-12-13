//! Native spreadsheet discussion records, separate from Notes and server comments.
//! The package schema follows ONLYOFFICE ThreadedComments.cpp (Ascensio System SIA,
//! 2010–2023, 17bd0351; see third_party/onlyoffice-xml-data/NOTICE).

use std::collections::BTreeSet;

use serde::{Deserialize, Serialize};

/// Native worksheet and workbook relationship types and the shared XML namespace.
pub const NAMESPACE: &str = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";
pub const THREAD_REL: &str = "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment";
pub const PERSON_REL: &str = "http://schemas.microsoft.com/office/2017/10/relationships/person";
pub const MAX_MESSAGES: usize = 100_000;
pub const MAX_BYTES: usize = 64 * 1024 * 1024;
pub const MAX_TEXT_UNITS: usize = 32_767;
pub const MAX_PART_BYTES: usize = 16 * 1024 * 1024;
// Match the parser's reservation before cloning each author or mention.
pub const MESSAGE_BYTES: usize = 200;
pub const MENTION_BYTES: usize = 150;
const CANONICAL_GUID_BYTES: usize = 38;

/// Workbook person-table identity projected beside every reference to that person.
#[derive(Debug, Default, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct Person {
    pub id: String,
    pub display_name: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub user_id: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub provider_id: Option<String>,
}

impl Person {
    /// Create a record using a prevalidated GUID. File fields never grant permissions.
    pub fn new(id: String, display_name: String, user_id: Option<String>, provider_id: Option<String>) -> Self {
        Self { id, display_name, user_id, provider_id }
    }

    /// Reject invalid identities and cap metadata before retaining references.
    pub fn validate(&self) -> Result<(), &'static str> {
        normalize_id(&self.id).ok_or("Invalid XLSX discussion person ID")?;
        if self.display_name.len() > 4096 || self.user_id.as_ref().is_some_and(|part| part.len() > 4096)
            || self.provider_id.as_ref().is_some_and(|part| part.len() > 4096)
        { return Err("XLSX discussion person data exceeds the metadata limit"); }
        Ok(())
    }

    /// Size of the projected identity, not just the shared XML table element.
    pub fn projected_bytes(&self) -> usize {
        110 + CANONICAL_GUID_BYTES + self.display_name.len() + self.user_id.as_ref().map_or(0, String::len)
            + self.provider_id.as_ref().map_or(0, String::len)
    }
}

/// A native mention covers UTF-16 code units, not UTF-8 byte positions.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct Mention {
    pub id: String,
    pub person: Person,
    pub start: u32,
    pub length: u32,
}

impl Mention {
    pub fn new(id: String, person: Person, start: u32, length: u32) -> Self {
        Self { id, person, start, length }
    }
}

/// Root or reply; the containing thread supplies the cell and reply parent ID.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct Message {
    pub id: String,
    pub author: Person,
    pub text: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub date: Option<String>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub mentions: Vec<Mention>,
}

impl Message {
    pub fn new(id: String, author: Person, text: String, date: Option<String>, mentions: Vec<Mention>) -> Self {
        Self { id, author, text, date, mentions }
    }

    /// Validate the authored body, including mention identities and UTF-16 boundaries.
    pub fn validate(&self) -> Result<(), &'static str> {
        normalize_id(&self.id).ok_or("Invalid XLSX discussion message ID")?;
        self.author.validate()?;
        if self.text.encode_utf16().count() > MAX_TEXT_UNITS || self.mentions.len() > MAX_TEXT_UNITS
            || self.date.as_deref().is_some_and(|value| !valid_datetime(value))
        { return Err("Invalid XLSX discussion timestamp or text length"); }
        if self.mentions.is_empty() { return Ok(()); }
        let units: Vec<u16> = self.text.encode_utf16().collect();
        let mut mentions = BTreeSet::new();
        let boundary = |index: usize| index == units.len()
            || units.get(index).is_some_and(|unit| !(0xdc00..=0xdfff).contains(unit));
        for mention in &self.mentions {
            let id = normalize_id(&mention.id).ok_or("Invalid XLSX discussion mention ID")?;
            mention.person.validate()?;
            let Some(end) = mention.start.checked_add(mention.length) else { return Err("Invalid XLSX discussion mention range"); };
            if !mentions.insert(id) || mention.length == 0 || !boundary(mention.start as usize) || !boundary(end as usize) {
                return Err("Duplicate XLSX discussion mention or invalid UTF-16 range");
            }
        }
        Ok(())
    }

    pub fn projected_bytes(&self) -> usize {
        let base = MESSAGE_BYTES + self.author.projected_bytes() + self.text.len();
        self.mentions.iter().fold(base, |size, mention| size.saturating_add(MENTION_BYTES + mention.person.projected_bytes()))
    }
}

/// At most one native thread is associated with a grid cell.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct CellThread {
    pub row: u32,
    pub col: u16,
    #[serde(default)]
    pub resolved: bool,
    pub root: Message,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub replies: Vec<Message>,
}

impl CellThread {
    pub fn new(row: u32, col: u16, resolved: bool, root: Message) -> Self {
        Self { row, col, resolved, root, replies: Vec::new() }
    }

    pub fn messages(&self) -> impl Iterator<Item = &Message> {
        std::iter::once(&self.root).chain(&self.replies)
    }
}

/// Spreadsheet GUIDs compare case-insensitively; write their canonical braced form.
pub fn normalize_id(value: &str) -> Option<String> {
    let inner = value.strip_prefix('{').and_then(|value| value.strip_suffix('}')).unwrap_or(value);
    if inner.len() != 36 || !inner.bytes().enumerate().all(|(index, byte)| {
        if matches!(index, 8 | 13 | 18 | 23) { byte == b'-' } else { byte.is_ascii_hexdigit() }
    }) { return None; }
    Some(format!("{{{}}}", inner.to_ascii_uppercase()))
}

fn valid_datetime(value: &str) -> bool {
    // Keep the lexical value (including offset and precision), not the host's clock zone.
    let bytes = value.as_bytes();
    if !(19..=48).contains(&bytes.len()) { return false; }
    for (index, byte) in bytes[..19].iter().enumerate() {
        let expected = match index { 4 | 7 => b'-', 10 => b'T', 13 | 16 => b':', _ => continue };
        if *byte != expected { return false; }
    }
    if !bytes[..19].iter().enumerate().all(|(index, part)| matches!(index, 4 | 7 | 10 | 13 | 16) || part.is_ascii_digit()) { return false; }
    let mut rest = &bytes[19..];
    if let Some(fraction) = rest.strip_prefix(b".") {
        let count = fraction.iter().take_while(|part| part.is_ascii_digit()).count();
        if count == 0 { return false; }
        rest = &fraction[count..];
    }
    rest.is_empty() || rest == b"Z" || (rest.len() == 6 && matches!(rest[0], b'+' | b'-') && rest[3] == b':'
        && [rest[1], rest[2], rest[4], rest[5]].iter().all(u8::is_ascii_digit))
}
