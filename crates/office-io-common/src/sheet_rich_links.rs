//! SpreadsheetML worksheet extension for links on UTF-16 cell text ranges.

use serde::{Deserialize, Serialize};

pub const EXTENSION_URI: &str = "{09A10C6D-36BE-4240-90A8-33DF681835FC}";
pub const NAMESPACE: &str = "urn:office-studio:sheet-rich-links:1";
pub const MAX_PROJECTION_BYTES: usize = 16 * 1024 * 1024;

#[derive(Debug, Serialize, Deserialize)]
#[non_exhaustive]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct CellLinks {
    pub reference: String,
    pub text_hash: String,
    pub native_target: Option<String>,
    pub promoted: bool,
    pub spans: Vec<LinkSpan>,
}

impl CellLinks {
    pub fn new(reference: String, text: &str, native_target: Option<String>, promoted: bool,
        spans: Vec<LinkSpan>) -> Self {
        Self { reference, text_hash: text_fingerprint(text), native_target, promoted, spans }
    }
}

#[derive(Debug, Serialize, Deserialize, PartialEq, Eq)]
#[non_exhaustive]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct LinkSpan {
    pub start: usize,
    pub end: usize,
    pub target: String,
    pub id: Option<String>,
    pub tooltip: Option<String>,
}

impl LinkSpan {
    pub fn new(start: usize, end: usize, target: String, id: Option<String>, tooltip: Option<String>) -> Self {
        Self { start, end, target, id, tooltip }
    }

    pub fn same_link(&self, other: &Self) -> bool {
        self.target == other.target && self.id == other.id && self.tooltip == other.tooltip
    }

    pub fn has_valid_metadata(&self) -> bool {
        valid_target(&self.target)
            && self.id.as_ref().is_none_or(|value| !value.is_empty() && value.len() <= 512)
            && self.tooltip.as_ref().is_none_or(|value| value.encode_utf16().count() <= 255)
    }
}

pub fn valid_target(target: &str) -> bool {
    if target.is_empty() || target.len() > 32_768 || target.chars().any(char::is_control) {
        return false;
    }
    target.starts_with('#') || target.split_once(':').is_some_and(|(scheme, rest)| {
        !rest.is_empty() && ["http", "https", "mailto"].iter().any(|allowed| scheme.eq_ignore_ascii_case(allowed))
    })
}

/// Tracks external changes to the native text while ignoring its run boundaries.
pub fn text_fingerprint(text: &str) -> String {
    let mut hash = 0xcbf29ce484222325_u64;
    for byte in text.bytes() {
        hash ^= u64::from(byte);
        hash = hash.wrapping_mul(0x100000001b3);
    }
    format!("{hash:016x}")
}
