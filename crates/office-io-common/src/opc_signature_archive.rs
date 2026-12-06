//! Prepare a byte-preserving XAdES v1.4.1 archive extension for one OPC signature.
//!
//! ETSI TS 101 903 v1.4.2 section 8.2.1 and RFC 3161 define the archive imprint
//! and its transport. ONLYOFFICE XMLSec signs the original OPC package signature.

use std::collections::BTreeMap;

use base64::prelude::{BASE64_STANDARD, Engine};
use quick_xml::events::Event;
use quick_xml::reader::Reader;

use crate::conditional_format_xml;
use crate::conditional_format_xml::Element;
use crate::opc_signature_parts;
use crate::opc_signature_parts::ContentTypes;
use crate::opc_signature_timestamp;
use crate::opc_signature_timestamp::TIMESTAMP_NONCE_BYTES;
use crate::opc_signature_xades::{PROPERTIES_TYPE, XADES, XADES_141, XADES_NAMESPACES};
use crate::opc_signature_xades_references;
use crate::opc_signature_xml::{C14N, CanonicalContext, SIGNATURE_XML_LIMIT};

use super::{ArchiveReferences, XMLDSIG_NAMESPACE};
#[path = "opc_signature_archive_evidence.rs"]
mod evidence;
pub use evidence::{ArchiveEvidence, ArchiveEvidenceKind};

/// An archive imprint and the insertion position in its original signature part.
#[derive(Debug)]
pub struct ArchiveTimestampPreparation {
    imprint: Vec<u8>,
    insertion: usize,
}

impl ArchiveTimestampPreparation {
    /// Prepare an imprint for an OPC signature with authenticated XAdES properties.
    /// Cryptographic signature and TSA trust checks are the caller's responsibility.
    pub fn prepare(
        parts: &BTreeMap<String, Vec<u8>>,
        signature_part: &str,
        maximum: usize,
    ) -> Result<Self, String> {
        let content =
            ContentTypes::parse(opc_signature_parts::part_xml(parts, "[Content_Types].xml")?)?;
        let (names, problems) = opc_signature_parts::signature_parts(parts, &content)?;
        if !problems.is_empty() || !names.iter().any(|part| part == signature_part) {
            return Err("SIGNATURE_INVALID_PACKAGE: invalid archive timestamp target".into());
        }
        let source = opc_signature_parts::part_xml(parts, signature_part)?;
        if source.len() > maximum {
            return Err("SIGNATURE_TIMESTAMP_BUDGET: archive signature XML exceeds budget".into());
        }
        let root = conditional_format_xml::parse(source)?;
        let target = ArchiveTarget::find(&root)?;
        let ArchiveTarget { object, properties, unsigned, signatures, path } = target;
        let namespace = properties.namespace.as_str();
        let ids = super::id_nodes(&root)?;
        let mut report = super::blank_report(signature_part);
        let authenticated =
            super::verify_references(&root, parts, &content, &ids, &mut report, maximum)?;
        if !report.integrity_valid || !report.coverage_complete {
            return Err("SIGNATURE_VERIFICATION_FAILED: archive target failed OPC checks".into());
        }

        let signed_info = super::one_child(&root, XMLDSIG_NAMESPACE, "SignedInfo")?;
        let signature_value = super::one_child(&root, XMLDSIG_NAMESPACE, "SignatureValue")?;
        let signed = super::one_child(properties, namespace, "SignedProperties")?;
        if !authenticated.contains(&std::ptr::from_ref(signed))
            || !signed_info.children.iter().any(|reference| {
                reference.is(XMLDSIG_NAMESPACE, "Reference")
                    && reference.attribute_ns("", "Type") == Some(PROPERTIES_TYPE)
                    && reference
                        .attribute_ns("", "URI")
                        .and_then(|uri| uri.strip_prefix('#'))
                        .and_then(|id| ids.get(id))
                        .is_some_and(|(node, _)| std::ptr::eq(*node, signed))
            })
        {
            return Err(
                "SIGNATURE_ARCHIVE_PREREQUISITE: XAdES signed properties are unauthenticated"
                    .into(),
            );
        }
        let context = CanonicalContext::default()
            .descend(&root)?
            .descend(object)?
            .descend(properties)?
            .descend(unsigned)?
            .descend(signatures)?;
        let archive = ArchiveReferences {
            parts,
            content: &content,
            ids: &ids,
            maximum,
        };
        let imprint = opc_signature_xades_references::archive_digest(
            &root,
            signature_value,
            object,
            signatures,
            &context,
            None,
            &archive,
        )?;
        let insertion = element_offset(source, &path, ElementBoundary::ClosingTag)?;
        Ok(Self { imprint, insertion })
    }

    /// Encode a bounded DER request without sending any Office or PKI bytes.
    pub fn request(&self, nonce: &[u8; TIMESTAMP_NONCE_BYTES]) -> Result<Vec<u8>, String> {
        opc_signature_timestamp::request_for_imprint(&self.imprint, nonce)
    }

    /// Check that the returned token binds the exact imprint and request nonce.
    pub fn checked_token<'data>(
        &self,
        response: &'data [u8],
        nonce: &[u8; TIMESTAMP_NONCE_BYTES],
        maximum: usize,
    ) -> Result<&'data [u8], String> {
        opc_signature_timestamp::checked_response_for_imprint(
            response,
            &self.imprint,
            nonce,
            maximum,
        )
    }

    /// Append a single detached timestamp property to the original XML bytes.
    pub fn append(self, xml: &mut Vec<u8>, token: &[u8], available: usize) -> Result<(), String> {
        if !xml
            .get(self.insertion..)
            .is_some_and(|rest| rest.starts_with(b"</"))
        {
            return Err(
                "SIGNATURE_INVALID_OWNER: original archive timestamp XML is missing".into(),
            );
        }
        let prefix = format!(
            r#"<xa:ArchiveTimeStamp xmlns:xa="{XADES_141}" xmlns:xades="{XADES}" xmlns:ds="{XMLDSIG_NAMESPACE}"><ds:CanonicalizationMethod Algorithm="{C14N}"/><xades:EncapsulatedTimeStamp>"#
        );
        let suffix = "</xades:EncapsulatedTimeStamp></xa:ArchiveTimeStamp>";
        let encoded_len = token.len().div_ceil(3).saturating_mul(4);
        let growth = prefix
            .len()
            .saturating_add(encoded_len)
            .saturating_add(suffix.len());
        let size = xml.len().saturating_add(growth);
        if token.is_empty()
            || token.len() > opc_signature_timestamp::TIMESTAMP_BYTE_LIMIT
            || size > SIGNATURE_XML_LIMIT
            || size.saturating_add(encoded_len) > available
        {
            return Err("SIGNATURE_TIMESTAMP_BUDGET: archive timestamp XML exceeds budget".into());
        }
        let encoded = BASE64_STANDARD.encode(token);
        xml.try_reserve_exact(growth)
            .map_err(|error| format!("SIGNATURE_TIMESTAMP_BUDGET: {error}"))?;
        let old_len = xml.len();
        xml.resize(size, 0);
        xml.copy_within(self.insertion..old_len, self.insertion + growth);
        let (opening, rest) =
            xml[self.insertion..self.insertion + growth].split_at_mut(prefix.len());
        let (value, closing) = rest.split_at_mut(encoded_len);
        opening.copy_from_slice(prefix.as_bytes());
        value.copy_from_slice(encoded.as_bytes());
        closing.copy_from_slice(suffix.as_bytes());
        Ok(())
    }
}

struct ArchiveTarget<'document> {
    object: &'document Element,
    properties: &'document Element,
    unsigned: &'document Element,
    signatures: &'document Element,
    path: [usize; 5],
}

impl<'document> ArchiveTarget<'document> {
    fn find(root: &'document Element) -> Result<Self, String> {
        let signature_id = root
            .attribute_ns("", "Id")
            .filter(|id| root.is(XMLDSIG_NAMESPACE, "Signature") && !id.is_empty())
            .ok_or("SIGNATURE_INVALID_XML: archive target signature lacks an Id")?;
        let target = format!("#{signature_id}");
        let mut qualifying = None;
        for (object_index, object) in root.children.iter().enumerate() {
            if !object.is(XMLDSIG_NAMESPACE, "Object") {
                continue;
            }
            for (index, properties) in object.children.iter().enumerate() {
                if properties.name == "QualifyingProperties"
                    && XADES_NAMESPACES.contains(&properties.namespace.as_str())
                    && properties.attribute_ns("", "Target") == Some(target.as_str())
                    && qualifying
                        .replace((object, properties, object_index, index))
                        .is_some()
                {
                    return Err(
                        "SIGNATURE_UNSUPPORTED_XADES_REFERENCE: multiple qualifying properties"
                            .into(),
                    );
                }
            }
        }
        let (object, properties, object_index, properties_index) = qualifying
            .ok_or("SIGNATURE_ARCHIVE_PREREQUISITE: missing XAdES qualifying properties")?;
        let namespace = properties.namespace.as_str();
        let unsigned = super::one_child(properties, namespace, "UnsignedProperties")?;
        let signatures = super::one_child(unsigned, namespace, "UnsignedSignatureProperties")?;
        if !signatures
            .children
            .iter()
            .any(|node| node.is(namespace, "SignatureTimeStamp"))
        {
            return Err("SIGNATURE_ARCHIVE_PREREQUISITE: missing signature timestamp".into());
        }
        let path = [
            0,
            object_index,
            properties_index,
            child_index(properties, unsigned)?,
            child_index(unsigned, signatures)?,
        ];
        Ok(Self { object, properties, unsigned, signatures, path })
    }
}

fn child_index(parent: &Element, child: &Element) -> Result<usize, String> {
    parent
        .children
        .iter()
        .position(|candidate| std::ptr::eq(candidate, child))
        .ok_or_else(|| "SIGNATURE_INVALID_XML: archive timestamp container is missing".into())
}

enum ElementBoundary { ClosingTag, After }

fn element_offset(source: &str, path: &[usize], boundary: ElementBoundary) -> Result<usize, String> {
    let mut reader = Reader::from_str(source);
    // Child indices track the parsed tree while the reader retains original byte offsets.
    let mut stack = vec![(0, 0)];
    loop {
        let offset = reader.buffer_position() as usize;
        let event = reader
            .read_event()
            .map_err(|error| format!("SIGNATURE_INVALID_XML: {error}"))?;
        match event {
            Event::Start(_) | Event::Empty(_) => {
                let Some((_, next_child)) = stack.last_mut() else {
                    break;
                };
                let index = *next_child;
                *next_child += 1;
                if matches!(event, Event::Start(_)) {
                    stack.push((index, 0));
                } else if matches!(boundary, ElementBoundary::After)
                    && stack.iter().skip(1).map(|&(index, _)| index).chain([index]).eq(path.iter().copied())
                {
                    return Ok(reader.buffer_position() as usize);
                }
            }
            Event::End(_) => {
                if stack.iter().skip(1).map(|&(index, _)| index).eq(path.iter().copied()) {
                    return Ok(match boundary {
                        ElementBoundary::ClosingTag => offset,
                        ElementBoundary::After => reader.buffer_position() as usize,
                    });
                }
                stack.pop();
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Err("SIGNATURE_INVALID_XML: archive timestamp insertion point is missing".into())
}
