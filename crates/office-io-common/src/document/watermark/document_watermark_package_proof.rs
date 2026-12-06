//! Bounded evidence for a native Word package before Office rewrites its names.
//! This supplements the author source; a reader must verify every recorded
//! content and resource edge before replaying an existing page-flow inverse.

use std::collections::BTreeSet;
use std::io::{self, Write};

use base64::Engine;
use base64::engine::general_purpose::STANDARD;
use serde::{Deserialize, Serialize};

use crate::conditional_format_xml as native;
use crate::document_custom_xml as opc;
use crate::document_watermark::Source;
use crate::sheet_watermark;

pub const NAMESPACE: &str = "urn:office-studio:document-watermark-package-proof:1";
pub const PART_NAME: &str = "customXml/officeDocumentWatermarkPackageProof.xml";
pub const MAX_PARTS: usize = 4096;
pub const MAX_JSON_BYTES: usize = 12 * 1024 * 1024;
pub const MAX_XML_BYTES: usize = 16 * 1024 * 1024;
/// Auxiliary evidence can exceed its budget without invalidating native content.
pub const LIMIT_CODE: &str = "DOCX_WATERMARK_PACKAGE_PROOF_LIMIT";

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct Part {
    pub part_name: String,
    pub content_type: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub xml: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub media_signature: Option<String>,
    pub byte_length: u64,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct PackageProof {
    pub version: u32,
    pub source_signature: String,
    pub main_part: String,
    pub source_part: String,
    pub parts: Vec<Part>,
}

impl Part {
    /// Retain normalized XML bytes, rather than an encoding-dependent length.
    pub fn from_xml(part_name: String, content_type: String, xml: String) -> Self {
        Self {
            part_name,
            content_type,
            byte_length: xml.len() as u64,
            xml: Some(xml),
            media_signature: None,
        }
    }

    /// Bind a binary part without copying it into the proof JSON.
    pub fn from_media(part_name: String, content_type: String, bytes: &[u8]) -> Self {
        Self {
            part_name,
            content_type,
            xml: None,
            media_signature: Some(sheet_watermark::media_fingerprint(bytes)),
            byte_length: bytes.len() as u64,
        }
    }
}

fn invalid(detail: &str) -> String {
    format!("DOCX_WATERMARK_PACKAGE_PROOF_INVALID: {detail}")
}

fn limit(detail: &str) -> String {
    format!("{LIMIT_CODE}: {detail}")
}

struct BoundedJson {
    bytes: Vec<u8>,
    maximum: usize,
    limit_hit: bool,
}

impl Write for BoundedJson {
    fn write(&mut self, input: &[u8]) -> io::Result<usize> {
        if input.len() > self.maximum.saturating_sub(self.bytes.len()) {
            self.limit_hit = true;
            return Err(io::Error::other("package proof JSON budget"));
        }
        let needed = self.bytes.len() + input.len();
        if needed > self.bytes.capacity() {
            let capacity = needed
                .max(self.bytes.capacity().saturating_mul(2))
                .min(self.maximum);
            if self
                .bytes
                .try_reserve_exact(capacity - self.bytes.len())
                .is_err()
            {
                self.limit_hit = true;
                return Err(io::Error::other("package proof JSON allocation"));
            }
        }
        self.bytes.extend_from_slice(input);
        Ok(input.len())
    }

    fn flush(&mut self) -> io::Result<()> {
        Ok(())
    }
}

fn bounded_json(value: &impl Serialize, maximum: usize) -> Result<Vec<u8>, String> {
    let mut output = BoundedJson {
        bytes: Vec::new(),
        maximum,
        limit_hit: false,
    };
    if let Err(error) = serde_json::to_writer(&mut output, value) {
        return Err(if output.limit_hit {
            limit("serialized proof budget or allocation")
        } else {
            invalid(&error.to_string())
        });
    }
    Ok(output.bytes)
}

fn signature(value: &str) -> bool {
    value.len() == 16
        && value
            .bytes()
            .all(|byte| byte.is_ascii_digit() || (b'a'..=b'f').contains(&byte))
}

/// Bind all retained fragments, scopes and native guards, including their order.
pub fn source_signature(source: &Source) -> Result<String, String> {
    source.validate()?;
    let data = bounded_json(source, MAX_JSON_BYTES)?;
    Ok(sheet_watermark::media_fingerprint(&data))
}

impl PackageProof {
    /// Construct a bounded proof bound to the complete retained author source.
    pub fn new(
        source: &Source,
        main_part: String,
        source_part: String,
        parts: Vec<Part>,
    ) -> Result<Self, String> {
        let proof = Self {
            version: 1,
            source_signature: source_signature(source)?,
            main_part,
            source_part,
            parts,
        };
        proof.validate()?;
        Ok(proof)
    }

    /// Validate identity and budgets before examining current native content.
    pub fn validate(&self) -> Result<(), String> {
        if self.version != 1 || !signature(&self.source_signature) {
            return Err(invalid("version/source identity"));
        }
        if self.parts.is_empty() {
            return Err(invalid("missing package parts"));
        }
        if self.parts.len() > MAX_PARTS {
            return Err(limit("part budget"));
        }
        let main = opc::part_name_key(&self.main_part)?;
        let source = opc::part_name_key(&self.source_part)?;
        if main == source {
            return Err(invalid("main/source owners must be distinct"));
        }
        let mut names = BTreeSet::new();
        let mut bytes = 0usize;
        for part in &self.parts {
            let key = opc::part_name_key(&part.part_name)?;
            if key == opc::part_name_key(PART_NAME)? || !names.insert(key) {
                return Err(invalid("duplicate/self-referential part"));
            }
            if !opc::valid_content_type(&part.content_type) || part.content_type.len() > 512 {
                return Err(invalid("content type"));
            }
            match (&part.xml, &part.media_signature) {
                (Some(xml), None) => {
                    if part.byte_length != xml.len() as u64 {
                        return Err(invalid("retained XML byte length"));
                    }
                    bytes = bytes
                        .checked_add(xml.len())
                        .filter(|count| *count <= MAX_JSON_BYTES)
                        .ok_or_else(|| limit("retained XML budget"))?;
                    native::parse(xml)?;
                }
                (None, Some(value)) if signature(value) => {
                    if part.byte_length > 256 * 1024 * 1024 {
                        return Err(limit("binary resource budget"));
                    }
                }
                _ => return Err(invalid("XML/media identity")),
            }
        }
        if !names.contains(&main) || !names.contains(&source) {
            return Err(invalid("main/author source coverage"));
        }
        let main_xml = self
            .parts
            .iter()
            .find(|part| opc::part_name_key(&part.part_name).is_ok_and(|key| key == main))
            .and_then(|part| part.xml.as_deref())
            .ok_or_else(|| invalid("main XML coverage"))?;
        if !native::parse(main_xml)?.is(crate::document_watermark::WORD_NS, "document") {
            return Err(invalid("main XML identity"));
        }
        let source_xml = self
            .parts
            .iter()
            .find(|part| opc::part_name_key(&part.part_name).is_ok_and(|key| key == source))
            .and_then(|part| part.xml.as_deref())
            .ok_or_else(|| invalid("author XML coverage"))?;
        let author = Source::from_xml(source_xml)?;
        if source_signature(&author)? != self.source_signature {
            return Err(invalid("retained author source identity"));
        }
        Ok(())
    }

    /// Encode the proof in an independent OPC custom XML envelope.
    pub fn to_xml(&self) -> Result<String, String> {
        self.validate()?;
        let bytes = bounded_json(self, MAX_JSON_BYTES)?;
        let encoded_length = bytes
            .len()
            .div_ceil(3)
            .checked_mul(4)
            .ok_or_else(|| limit("source XML size overflow"))?;
        // Reserve the complete envelope in the same budget before base64 allocates.
        let envelope = format!(
            "<documentWatermarkPackageProof xmlns=\"{NAMESPACE}\" version=\"1\" \
             encoding=\"base64\"></documentWatermarkPackageProof>"
        );
        if encoded_length > MAX_XML_BYTES.saturating_sub(envelope.len()) {
            return Err(limit("source XML budget"));
        }
        let xml = format!(
            "<documentWatermarkPackageProof xmlns=\"{NAMESPACE}\" version=\"1\" \
             encoding=\"base64\">{}</documentWatermarkPackageProof>",
            STANDARD.encode(bytes)
        );
        if xml.len() > MAX_XML_BYTES {
            return Err(limit("source XML budget"));
        }
        Ok(xml)
    }

    /// Decode only the known protocol; malformed controls never authorize replay.
    pub fn from_xml(xml: &str) -> Result<Self, String> {
        if xml.len() > MAX_XML_BYTES {
            return Err(limit("source XML budget"));
        }
        let root = native::parse(xml)?;
        if !root.is(NAMESPACE, "documentWatermarkPackageProof")
            || !root.children.is_empty()
            || root
                .content
                .iter()
                .any(|item| !matches!(item, native::Content::Text(_)))
        {
            return Err(invalid("source envelope"));
        }
        for name in root.attrs.keys() {
            if name != "xmlns"
                && !name.starts_with("xmlns:")
                && !["version", "encoding"].contains(&name.as_str())
            {
                return Err(invalid("source envelope attributes"));
            }
        }
        if root.attribute_ns("", "version") != Some("1")
            || root.attribute_ns("", "encoding") != Some("base64")
        {
            return Err(invalid("source version/encoding"));
        }
        let text = root
            .text
            .chars()
            .filter(|value| !value.is_whitespace())
            .collect::<String>();
        let bytes = STANDARD
            .decode(text)
            .map_err(|_| invalid("source payload encoding"))?;
        if bytes.len() > MAX_JSON_BYTES {
            return Err(limit("source payload budget"));
        }
        let proof: Self = serde_json::from_slice(&bytes)
            .map_err(|error| invalid(&format!("source payload: {error}")))?;
        proof.validate()?;
        Ok(proof)
    }
}

#[cfg(test)]
#[path = "document_watermark_package_proof_tests.rs"]
mod tests;
