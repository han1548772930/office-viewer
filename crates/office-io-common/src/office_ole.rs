//! Per-occurrence attachment names and online Unit identities. Native bytes and
//! presentations remain in their actual OPC parts, independently of this data.

use base64::Engine as _;
use base64::engine::general_purpose::STANDARD;
use serde::{Deserialize, Serialize};
use serde_json::Value;

use crate::conditional_format_xml::{self as xml, Element};
use crate::office_embed;

pub const METADATA_KEY: &str = "officeOleAttachment";
pub const BOOKMARK_PREFIX: &str = "office_ole_v1_";
const MAX_OCCURRENCE_BYTES: usize = 32 * 1024;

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
