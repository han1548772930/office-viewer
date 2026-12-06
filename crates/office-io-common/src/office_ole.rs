//! Per-occurrence attachment names and online Unit identities. Native bytes and
//! presentations remain in their actual OPC parts, independently of this data.

use base64::Engine as _;
use base64::engine::general_purpose::STANDARD;
use serde::{Deserialize, Serialize};
use serde_json::Value;
use sha2::{Digest, Sha256};

use crate::conditional_format_xml::{self as xml, Element};
use crate::office_embed;

pub const METADATA_KEY: &str = "officeOleAttachment";
pub const BOOKMARK_PREFIX: &str = "office_ole_v1_";
const MAX_OCCURRENCE_BYTES: usize = 32 * 1024;
pub const MAX_NATIVE_PAYLOAD_BYTES: usize = 16 * 1024 * 1024;

pub fn native_payload_sha256(bytes: &[u8]) -> String {
    format!("{:x}", Sha256::digest(bytes))
}

pub struct NativeRecord<'a> {
    pub bytes: &'a [u8],
    pub name: String,
    pub payload_offset: usize,
    pub record_end: usize,
}

/// Ole10Native prefixes the embedded file with three ANSI strings and the file
/// size. Leave the raw header and any suffix available to the native writer.
pub fn native_record(bytes: &[u8]) -> Result<NativeRecord<'_>, String> {
    fn read<'a>(bytes: &'a [u8], position: &mut usize, length: usize) -> Result<&'a [u8], String> {
        let end = position.checked_add(length).ok_or("Ole10Native size overflow")?;
        let field = bytes.get(*position..end).ok_or("Truncated Ole10Native record")?;
        *position = end;
        Ok(field)
    }
    fn length(bytes: &[u8], position: &mut usize) -> Result<usize, String> {
        Ok(u32::from_le_bytes(read(bytes, position, 4)?.try_into().expect("four bytes")) as usize)
    }
    fn string(bytes: &[u8], position: &mut usize) -> Result<String, String> {
        let remaining = bytes.get(*position..).ok_or("Invalid Ole10Native string boundary")?;
        let end = remaining.iter().take(4097).position(|byte| *byte == 0)
            .ok_or("Ole10Native strings must terminate within 4096 bytes")?;
        let raw = &read(bytes, position, end + 1)?[..end];
        if let Ok(value) = std::str::from_utf8(raw) {
            return Ok(value.into());
        }
        const WINDOWS_1252: [char; 32] = [
            '\u{20ac}', '\u{81}', '\u{201a}', '\u{192}', '\u{201e}', '\u{2026}', '\u{2020}', '\u{2021}',
            '\u{2c6}', '\u{2030}', '\u{160}', '\u{2039}', '\u{152}', '\u{8d}', '\u{17d}', '\u{8f}',
            '\u{90}', '\u{2018}', '\u{2019}', '\u{201c}', '\u{201d}', '\u{2022}', '\u{2013}', '\u{2014}',
            '\u{2dc}', '\u{2122}', '\u{161}', '\u{203a}', '\u{153}', '\u{9d}', '\u{17e}', '\u{178}',
        ];
        Ok(raw.iter().map(|byte| match byte {
            0x80..=0x9f => WINDOWS_1252[usize::from(*byte - 0x80)],
            _ => char::from(*byte),
        }).collect())
    }
    let mut position = 0;
    let record_end = length(bytes, &mut position)?.checked_add(4).ok_or("Ole10Native size overflow")?;
    let record = bytes.get(..record_end).ok_or("Ole10Native size exceeds the containing stream")?;
    if read(record, &mut position, 2)? != [2, 0] {
        return Err("Unsupported Ole10Native flags".into());
    }
    let label = string(record, &mut position)?;
    let file = string(record, &mut position)?;
    read(record, &mut position, 4)?;
    string(record, &mut position)?;
    let size = length(record, &mut position)?;
    if size == 0 || size > MAX_NATIVE_PAYLOAD_BYTES {
        return Err("Ole10Native payload exceeds the child byte budget".into());
    }
    let payload_offset = position;
    let payload = read(record, &mut position, size)?;
    let name = file.rsplit(['/', '\\']).find(|item| !item.is_empty()).unwrap_or(&label).to_owned();
    Ok(NativeRecord { bytes: payload, name, payload_offset, record_end })
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct Occurrence {
    version: u8,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    attachment_id: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    file_name: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    online_unit: Option<OnlineUnit>,
    status: Status,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct OnlineUnit {
    unit_id: String,
    #[serde(rename = "type")]
    unit_type: u8,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "kebab-case")]
enum Status {
    Ready,
    Opaque,
    ExternalUnavailable,
}

fn invalid(message: &str) -> String {
    format!("OFFICE_OLE_OCCURRENCE_INVALID: {message}")
}

/// Word's bookmark follows the actual native OLE run when adjacent text moves.
pub fn valid_bookmark(value: &str) -> bool {
    value.len() <= 40
        && value.strip_prefix(BOOKMARK_PREFIX).is_some_and(|suffix| {
            !suffix.is_empty() && suffix.bytes().all(|byte| byte.is_ascii_digit())
        })
}

impl Occurrence {
    pub fn from_metadata(metadata: &Value) -> Result<Option<Self>, String> {
        metadata.get(METADATA_KEY).map(Self::from_value).transpose()
    }

    fn from_value(value: &Value) -> Result<Self, String> {
        let occurrence = Self::deserialize(value).map_err(|error| invalid(&error.to_string()))?;
        occurrence.validate()?;
        Ok(occurrence)
    }

    fn validate(&self) -> Result<(), String> {
        if self.version != 1
            || self.attachment_id.as_ref().is_some_and(|value| {
                value.len() != 64
                    || !value.bytes().all(|byte| byte.is_ascii_digit() || (b'a'..=b'f').contains(&byte))
            })
            || self.file_name.as_ref().is_some_and(|value| value.chars().count() > 4096)
            || self.online_unit.as_ref().is_some_and(|unit| {
                !matches!(unit.unit_type, 1 | 2)
                    || unit.unit_id.is_empty()
                    || unit.unit_id.chars().count() > 4096
                    || unit.unit_id.chars().any(char::is_control)
            })
        {
            return Err(invalid("invalid occurrence identity, name, status or online Unit"));
        }
        Ok(())
    }

    /// The typed payload contains no file bytes or application URL.
    pub fn element(&self, marker: &str) -> Result<String, String> {
        self.validate()?;
        if !valid_bookmark(marker) {
            return Err(invalid("invalid Word occurrence bookmark"));
        }
        let bytes = serde_json::to_vec(self).map_err(|error| invalid(&error.to_string()))?;
        if bytes.len() > MAX_OCCURRENCE_BYTES {
            return Err(invalid("occurrence exceeds its metadata budget"));
        }
        Ok(format!(
            "<ov:oleOccurrence marker=\"{}\">{}</ov:oleOccurrence>",
            xml::escape(marker),
            STANDARD.encode(bytes)
        ))
    }

    pub fn from_element(element: &Element) -> Result<Self, String> {
        if !element.is(office_embed::NAMESPACE, "oleOccurrence")
            || !element.children.is_empty()
            || !element.attribute_ns("", "marker").is_some_and(valid_bookmark)
            || element.text.len() > MAX_OCCURRENCE_BYTES.div_ceil(3) * 4
        {
            return Err(invalid("invalid occurrence registry element"));
        }
        let bytes = STANDARD.decode(element.text.trim()).map_err(|error| invalid(&error.to_string()))?;
        if bytes.len() > MAX_OCCURRENCE_BYTES {
            return Err(invalid("occurrence exceeds its metadata budget"));
        }
        Self::from_value(&serde_json::from_slice(&bytes).map_err(|error| invalid(&error.to_string()))?)
    }

    pub fn value(&self) -> Result<Value, String> {
        self.validate()?;
        serde_json::to_value(self).map_err(|error| invalid(&error.to_string()))
    }
}

#[cfg(test)]
mod tests {
    use serde_json::json;

    use super::Occurrence;
    use crate::conditional_format_xml;
    use crate::office_embed;

    #[test]
    fn occurrence_roundtrip_keeps_name_and_online_identity_without_file_bytes() {
        let value = json!({"officeOleAttachment":{"version":1,"attachmentId":"a".repeat(64),
            "fileName":"自定义名称.xlsx","onlineUnit":{"unitId":"independent-unit","type":2},"status":"ready"}});
        let occurrence = Occurrence::from_metadata(&value).expect("typed occurrence must decode")
            .expect("metadata contains the occurrence");
        let source = format!("<ov:anchors xmlns:ov=\"{}\">{}</ov:anchors>", office_embed::NAMESPACE,
            occurrence.element("office_ole_v1_7").expect("bookmark is valid"));
        let root = conditional_format_xml::parse(&source).expect("registry XML must parse");
        let restored = Occurrence::from_element(&root.children[0]).expect("typed element must decode");
        assert_eq!(restored.value().expect("occurrence must serialize"), value["officeOleAttachment"]);
        assert!(!source.contains("dataBase64"), "registry must not duplicate native file bytes");
    }

    #[test]
    fn unknown_fields_unit_types_and_bookmarks_are_rejected() {
        for payload in [json!({"version":1,"status":"ready","onlineUnit":{"unitId":"unit","type":3}}),
            json!({"version":1,"status":"ready","url":"https://example.invalid"}),
            json!({"version":1,"status":"missing"})] {
            assert!(Occurrence::from_metadata(&json!({"officeOleAttachment":payload})).is_err(),
                "invalid transport data must fail before Office write");
        }
        assert!(!super::valid_bookmark("office_ole_v1_7-extra"), "bookmark must have one decimal identity");
    }
}
