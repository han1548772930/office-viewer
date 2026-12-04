//! Retained XML import provenance. It never overrides subsequently edited cells.

use serde::{Deserialize, Serialize};

pub const NAMESPACE: &str = "urn:office-studio:xml-data-import:1";
pub const SPREADSHEETML_NAMESPACE: &str = "urn:schemas-microsoft-com:office:spreadsheet";
pub const SOURCE_LIMIT: usize = 16 * 1024 * 1024;
pub const SOURCE_PART_LIMIT: usize = 32 * 1024 * 1024;
pub const REGISTRY_LIMIT: usize = 1024 * 1024;
pub const RETAINED_SOURCE_LIMIT: usize = 64 * 1024 * 1024;
pub const SOURCE_RELATIONSHIP: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml";

#[derive(Debug, Clone, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct Range {
    pub start_row: u32,
    pub end_row: u32,
    pub start_col: u16,
    pub end_col: u16,
}

impl Range {
    pub fn validate(&self) -> Result<(), String> {
        if self.start_row > self.end_row
            || self.start_col > self.end_col
            || self.end_row >= 1_048_576
            || self.end_col >= 16_384
            || u64::from(self.end_row - self.start_row + 1)
                * u64::from(self.end_col - self.start_col + 1)
                > 250_000
        {
            return Err("XML_DATA_RANGE: invalid retained XML import rectangle".into());
        }
        Ok(())
    }
}

#[derive(Debug, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct Import {
    pub version: u32,
    pub range: Range,
    pub source: String,
}

impl Import {
    pub fn validate(&self) -> Result<(), String> {
        if self.version != 1 || self.source.is_empty() || self.source.len() > SOURCE_LIMIT {
            return Err("XML_DATA_SOURCE: invalid retained XML source or budget".into());
        }
        self.range.validate()?;
        // Shared parser rejects malformed XML and external entities.
        crate::conditional_format_xml::parse(&self.source)?;
        Ok(())
    }
}

/// Validate retained legacy workbook XML, which is provenance, not live sheet data.
pub fn validate_spreadsheetml_source(source: &str) -> Result<(), String> {
    if source.is_empty() || source.len() > SOURCE_LIMIT {
        return Err("Invalid retained SpreadsheetML source size".into());
    }
    let root = crate::conditional_format_xml::parse(source.trim_start_matches('\u{feff}'))?;
    if !root.is(SPREADSHEETML_NAMESPACE, "Workbook") {
        return Err("Retained SpreadsheetML source must be a legacy XML Workbook".into());
    }
    Ok(())
}

/// Encode the retained decoded source according to its XML declaration.
/// This preserves UTF-16 declarations instead of writing mislabeled UTF-8.
pub fn source_bytes(text: &str) -> Result<Vec<u8>, String> {
    if text.len() > SOURCE_LIMIT {
        return Err("XML source exceeds budget".into());
    }
    let mut reader = quick_xml::Reader::from_str(text.trim_start_matches('\u{feff}'));
    let encoding = match reader.read_event().map_err(|e| e.to_string())? {
        quick_xml::events::Event::Decl(declaration) => declaration
            .encoding()
            .transpose()
            .map_err(|e| e.to_string())?
            .map(|value| String::from_utf8_lossy(&value).to_ascii_lowercase()),
        _ => None,
    };
    match encoding.as_deref() {
        None | Some("utf-8" | "utf8") => Ok(text.as_bytes().to_vec()),
        Some("utf-16" | "utf-16le" | "utf-16be") => {
            let big = encoding.as_deref() == Some("utf-16be");
            let mut bytes = Vec::new();
            bytes
                .try_reserve(text.len().saturating_mul(2).saturating_add(2))
                .map_err(|_| "XML source allocation failed")?;
            bytes.extend(if big { [0xfe, 0xff] } else { [0xff, 0xfe] });
            for unit in text.encode_utf16() {
                bytes.extend(if big {
                    unit.to_be_bytes()
                } else {
                    unit.to_le_bytes()
                });
            }
            if bytes.len() > SOURCE_PART_LIMIT {
                return Err("XML source part exceeds budget".into());
            }
            Ok(bytes)
        }
        Some(_) => Err("XML source declaration requires an unsupported encoding".into()),
    }
}

pub fn decode_source(bytes: &[u8]) -> Result<String, String> {
    if bytes.len() > SOURCE_PART_LIMIT {
        return Err("XML source part exceeds budget".into());
    }
    let text = if bytes.starts_with(&[0xff, 0xfe]) || bytes.starts_with(&[0xfe, 0xff]) {
        if bytes.len() % 2 != 0 {
            return Err("Incomplete XML UTF-16 unit".into());
        }
        let big = bytes[0] == 0xfe;
        let units = bytes[2..].chunks_exact(2).map(|pair| {
            if big {
                u16::from_be_bytes([pair[0], pair[1]])
            } else {
                u16::from_le_bytes([pair[0], pair[1]])
            }
        });
        let mut text = String::new();
        for value in char::decode_utf16(units) {
            let value = value.map_err(|_| "Invalid XML UTF-16")?;
            if text.len() + value.len_utf8() > SOURCE_LIMIT {
                return Err("Decoded XML source exceeds budget".into());
            }
            text.push(value);
        }
        text
    } else {
        String::from_utf8(bytes.to_vec()).map_err(|e| e.to_string())?
    };
    if text.len() > SOURCE_LIMIT {
        return Err("Decoded XML source exceeds budget".into());
    }
    Ok(text)
}

#[cfg(test)]
mod tests {
    #[test]
    fn retained_sources_follow_their_declared_encoding() {
        for encoding in ["UTF-8", "UTF-16", "UTF-16LE", "UTF-16BE"] {
            let source = format!("<?xml version=\"1.0\" encoding=\"{encoding}\"?><r>中文😀</r>");
            let bytes = super::source_bytes(&source).expect("supported source encoding");
            assert_eq!(super::decode_source(&bytes).expect("valid source"), source);
            if encoding == "UTF-16BE" {
                assert!(
                    bytes.starts_with(&[0xfe, 0xff]),
                    "big endian source requires its BOM"
                );
            }
        }
    }

    #[test]
    fn malformed_utf16_and_unsupported_declarations_are_rejected() {
        assert!(
            super::decode_source(&[0xff, 0xfe, 0x00]).is_err(),
            "partial units cannot be decoded"
        );
        assert!(
            super::decode_source(&[0xff, 0xfe, 0x00, 0xd8]).is_err(),
            "unpaired surrogate cannot be decoded"
        );
        assert!(
            super::source_bytes("<?xml version=\"1.0\" encoding=\"unknown\"?><r/>").is_err(),
            "unsupported encodings cannot be mislabeled UTF-8"
        );
    }
}
