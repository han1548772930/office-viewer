//! Authenticated Office XMLDSIG references and package coverage.
//!
//! Adapted from ONLYOFFICE OOXMLVerifier.cpp / XmlTransform.h at
//! 17bd0351dd86be42e98382086938e18969a4e7ab. XML namespace/Id resolution is
//! explicit; only authenticated manifests contribute to package coverage.
//! Cryptographic verification and certificate trust are separate platform steps.

use std::borrow::Cow;
use std::cell::Cell;
use std::collections::{BTreeMap, BTreeSet};

use base64::prelude::{BASE64_STANDARD, Engine};
use serde::{Deserialize, Serialize};

use crate::conditional_format_xml;
use crate::conditional_format_xml::Element;
use crate::opc_signature_certificate;
use crate::opc_signature_certificate::{CertificateInfo, DigestAlgorithm};
use crate::opc_signature_parts;
use crate::opc_signature_parts::ContentTypes;
use crate::opc_signature_xades;
use crate::opc_signature_xades::EncapsulatedTimestamp;
pub use crate::opc_signature_xades::TimestampKind;
use crate::opc_signature_xades::ValidationValues;
use crate::opc_signature_xades::distributed::{self, DistributedProperties};
pub use crate::opc_signature_xades_references::ValidationReferenceStatus;
use crate::opc_signature_xml;
use crate::opc_signature_xml::CanonicalContext;

#[path = "opc_signature_archive.rs"]
mod archive;
pub use archive::{ArchiveEvidence, ArchiveEvidenceKind, ArchiveTimestampPreparation};
#[path = "opc_signature_transforms.rs"]
mod transforms;
use transforms::{NodeSet, SameDocument};
#[path = "opc_signature_uri.rs"]
pub(crate) mod uri;
use uri::XmlBaseIndex;

pub const XMLDSIG_NAMESPACE: &str = "http://www.w3.org/2000/09/xmldsig#";
pub const OFFICE_SIGNATURE_NAMESPACE: &str = "http://schemas.microsoft.com/office/2006/digsig";
pub const SHA256_URI: &str = "http://www.w3.org/2001/04/xmlenc#sha256";
pub const RSA_SHA256_URI: &str = "http://www.w3.org/2001/04/xmldsig-more#rsa-sha256";

/// WebCrypto parameters retain the original XMLDSIG algorithm, including PSS
/// salt length. An unsupported algorithm never degrades to a default hash.
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct SignatureAlgorithm {
    pub uri: String,
    pub name: String,
    pub hash: String,
    pub salt_length: Option<u32>,
}

impl SignatureAlgorithm {
    pub fn parse(uri: &str) -> Result<Self, String> {
        let (name, hash, salt_length) = match uri {
            "http://www.w3.org/2000/09/xmldsig#rsa-sha1" => ("RSASSA-PKCS1-v1_5", "SHA-1", None),
            "http://www.w3.org/2001/04/xmldsig-more#rsa-sha224" => {
                ("RSASSA-PKCS1-v1_5", "SHA-224", None)
            }
            RSA_SHA256_URI => ("RSASSA-PKCS1-v1_5", "SHA-256", None),
            "http://www.w3.org/2001/04/xmldsig-more#rsa-sha384" => {
                ("RSASSA-PKCS1-v1_5", "SHA-384", None)
            }
            "http://www.w3.org/2001/04/xmldsig-more#rsa-sha512" => {
                ("RSASSA-PKCS1-v1_5", "SHA-512", None)
            }
            "http://www.w3.org/2001/04/xmldsig-more#ecdsa-sha1" => ("ECDSA", "SHA-1", None),
            "http://www.w3.org/2001/04/xmldsig-more#ecdsa-sha224" => ("ECDSA", "SHA-224", None),
            "http://www.w3.org/2001/04/xmldsig-more#ecdsa-sha256" => ("ECDSA", "SHA-256", None),
            "http://www.w3.org/2001/04/xmldsig-more#ecdsa-sha384" => ("ECDSA", "SHA-384", None),
            "http://www.w3.org/2001/04/xmldsig-more#ecdsa-sha512" => ("ECDSA", "SHA-512", None),
            "http://www.w3.org/2007/05/xmldsig-more#sha256-rsa-MGF1" => {
                ("RSA-PSS", "SHA-256", Some(32))
            }
            "http://www.w3.org/2007/05/xmldsig-more#sha384-rsa-MGF1" => {
                ("RSA-PSS", "SHA-384", Some(48))
            }
            "http://www.w3.org/2007/05/xmldsig-more#sha512-rsa-MGF1" => {
                ("RSA-PSS", "SHA-512", Some(64))
            }
            _ => return Err(format!("SIGNATURE_UNSUPPORTED_ALGORITHM: {uri}")),
        };
        Ok(Self {
            uri: uri.into(),
            name: name.into(),
            hash: hash.into(),
            salt_length,
        })
    }
}

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct ReferenceReport {
    pub uri: String,
    pub scope: String,
    pub digest_valid: bool,
    pub error: Option<String>,
}

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct SignatureReport {
    pub part_name: String,
    pub signature_id: String,
    pub signing_time: Option<String>,
    pub purpose: Option<String>,
    pub signature_algorithm: Option<SignatureAlgorithm>,
    pub integrity_valid: bool,
    pub coverage_complete: bool,
    pub references: Vec<ReferenceReport>,
    pub unsigned_parts: Vec<String>,
    pub unsigned_relationships: Vec<String>,
    pub errors: Vec<String>,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub missing_external_references: Vec<String>,
    pub validation_references: Option<ValidationReferenceStatus>,
}

/// Retained cryptographic inputs. Only the platform can decide whether the
/// SignatureValue matches a public key and whether its certificate is trusted.
#[derive(Debug)]
#[non_exhaustive]
pub struct SignatureVerificationPlan {
    pub report: SignatureReport,
    pub signed_info: Vec<u8>,
    pub signature_value: Vec<u8>,
    pub certificates: Vec<CertificateInfo>,
    pub signer_indexes: Option<Vec<usize>>,
    pub revocation_lists: Vec<Vec<u8>>,
    pub ocsp_responses: Vec<Vec<u8>>,
    pub revocation_problems: Vec<String>,
    pub timestamps: Vec<EncapsulatedTimestamp>,
    pub timestamp_problems: Vec<String>,
    pub validation_timestamps: Vec<EncapsulatedTimestamp>,
    pub validation_timestamp_problems: Vec<String>,
    pub timestamp_validation_values: ValidationValues,
}

fn blank_report(part: &str) -> SignatureReport {
    SignatureReport {
        part_name: part.into(),
        signature_id: String::new(),
        signing_time: None,
        purpose: None,
        signature_algorithm: None,
        integrity_valid: false,
        coverage_complete: false,
        references: Vec::new(),
        unsigned_parts: Vec::new(),
        unsigned_relationships: Vec::new(),
        errors: Vec::new(),
        missing_external_references: Vec::new(),
        validation_references: None,
    }
}

/// Require exactly one child by expanded name rather than a prefix/local-name
/// lookup. Duplicate SignedInfo, DigestValue or KeyInfo are rejected.
pub fn one_child<'a>(
    node: &'a Element,
    namespace: &str,
    name: &str,
) -> Result<&'a Element, String> {
    let mut children = node
        .children
        .iter()
        .filter(|child| child.is(namespace, name));
    let result = children
        .next()
        .ok_or_else(|| format!("SIGNATURE_INVALID_XML: {} lacks {name}", node.name))?;
    if children.next().is_some() {
        return Err(format!("SIGNATURE_INVALID_XML: duplicate {name}"));
    }
    Ok(result)
}

pub fn optional_child<'a>(
    node: &'a Element,
    namespace: &str,
    name: &str,
) -> Result<Option<&'a Element>, String> {
    let count = node
        .children
        .iter()
        .filter(|child| child.is(namespace, name))
        .count();
    if count == 0 {
        Ok(None)
    } else {
        one_child(node, namespace, name).map(Some)
    }
}

/// Decode XML base64 with only XML whitespace removed and a hard byte budget.
pub fn decode_base64(value: &str, maximum: usize) -> Result<Vec<u8>, String> {
    if value.len() > maximum.saturating_mul(4).saturating_add(1024) {
        return Err("SIGNATURE_MEMORY_LIMIT: base64 input exceeds its budget".into());
    }
    let compact: String = value
        .chars()
        .filter(|character| !matches!(character, ' ' | '\t' | '\r' | '\n'))
        .collect();
    if compact.len().saturating_add(3) / 4 * 3 > maximum.saturating_add(2) {
        return Err("SIGNATURE_MEMORY_LIMIT: decoded input exceeds its budget".into());
    }
    let result = BASE64_STANDARD
        .decode(compact)
        .map_err(|error| format!("SIGNATURE_INVALID_XML: invalid base64: {error}"))?;
    if result.len() > maximum {
        return Err("SIGNATURE_MEMORY_LIMIT: decoded input exceeds its budget".into());
    }
    Ok(result)
}

fn verified_element_id(node: &Element) -> Result<Option<&str>, String> {
    let id = node.attribute_ns("", "Id");
    let xml_id = node.attribute_ns(opc_signature_xml::XML_NAMESPACE, "id");
    if id.is_some() && xml_id.is_some() && id != xml_id {
        return Err("SIGNATURE_INVALID_XML: ambiguous element Id".into());
    }
    let id = id.or(xml_id);
    if id.is_some_and(|id| id.is_empty() || id.len() > EXTERNAL_REFERENCE_URI_LIMIT) {
        return Err("SIGNATURE_INVALID_XML: invalid element Id".into());
    }
    Ok(id)
}

pub(crate) fn id_nodes<'a>(
    root: &'a Element,
) -> Result<BTreeMap<String, (&'a Element, CanonicalContext)>, String> {
    fn visit<'a>(
        node: &'a Element,
        inherited: &CanonicalContext,
        result: &mut BTreeMap<String, (&'a Element, CanonicalContext)>,
    ) -> Result<(), String> {
        if let Some(id) = verified_element_id(node)?
            && result
                .insert(id.into(), (node, inherited.clone()))
                .is_some()
        {
            return Err("SIGNATURE_INVALID_XML: duplicate element Id".into());
        }
        let next = inherited.descend(node)?;
        for child in &node.children {
            visit(child, &next, result)?;
        }
        Ok(())
    }
    let mut result = BTreeMap::new();
    visit(root, &CanonicalContext::default(), &mut result)?;
    Ok(result)
}

pub(crate) fn detached_id_node<'data>(
    root: &'data Element,
    id: &str,
    maximum: usize,
) -> Result<Option<(&'data Element, CanonicalContext)>, String> {
    struct Search<'data> {
        ids: BTreeSet<&'data str>,
        parents: Vec<&'data Element>,
        result: Option<(&'data Element, CanonicalContext)>,
        remaining: usize,
    }
    impl<'data> Search<'data> {
        fn visit(&mut self, node: &'data Element, target: &str) -> Result<(), String> {
            if let Some(id) = verified_element_id(node)? {
                self.remaining = self
                    .remaining
                    .checked_sub(32)
                    .ok_or("SIGNATURE_MEMORY_LIMIT: detached XML ID index exceeds its budget")?;
                if !self.ids.insert(id) {
                    return Err("SIGNATURE_INVALID_XML: duplicate element Id".into());
                }
                if id == target {
                    let context = self
                        .parents
                        .iter()
                        .try_fold(CanonicalContext::default(), |context, parent| {
                            context.descend(parent)
                        })?;
                    self.result = Some((node, context));
                }
            }
            self.parents.push(node);
            for child in &node.children {
                self.visit(child, target)?;
            }
            self.parents.pop();
            Ok(())
        }
    }
    let mut search = Search {
        ids: BTreeSet::new(),
        parents: Vec::new(),
        result: None,
        remaining: maximum,
    };
    search.visit(root, id)?;
    Ok(search.result)
}

pub(crate) fn inclusive_prefixes(transform: &Element) -> Result<BTreeSet<String>, String> {
    let mut prefixes = BTreeSet::new();
    for child in &transform.children {
        if !child.is(opc_signature_xml::EXCLUSIVE_C14N, "InclusiveNamespaces") {
            return Err(
                "SIGNATURE_UNSUPPORTED_TRANSFORM: unknown canonicalization parameter".into(),
            );
        }
        let value = opc_signature_parts::required_attribute(child, "PrefixList")?;
        prefixes.extend(value.split_whitespace().map(String::from));
    }
    Ok(prefixes)
}

struct ReferencePayload<'a> {
    bytes: Cow<'a, [u8]>,
    part: Option<String>,
    relationships: BTreeSet<String>,
    authenticated_node: Option<&'a Element>,
}

pub const EXTERNAL_REFERENCE_COUNT_LIMIT: usize = 32;
pub const EXTERNAL_REFERENCE_BYTE_LIMIT: usize = 16 * 1024 * 1024;
pub const EXTERNAL_REFERENCE_URI_LIMIT: usize = 4096;

/// Opaque URI bindings explicitly supplied by the verification caller. The
/// byte slices stay caller-owned. The verifier never opens the reference URI.
#[derive(Default)]
pub struct ExternalReferences<'data> {
    entries: BTreeMap<&'data str, &'data [u8]>,
    retained_bytes: usize,
}

/// Validate the lexical key before passing it to an out-of-band binding.
pub fn valid_external_reference_uri(uri: &str) -> bool {
    !uri.is_empty()
        && uri.len() <= EXTERNAL_REFERENCE_URI_LIMIT
        && (!uri.starts_with('/') || uri.starts_with("//"))
        && !uri.contains(['#', '\\'])
        && !uri
            .chars()
            .any(|character| character.is_control() || character.is_whitespace())
}

impl<'data> ExternalReferences<'data> {
    /// Reject ambiguous bindings before any signature is evaluated.
    pub fn new(
        entries: impl IntoIterator<Item = (&'data str, &'data [u8])>,
    ) -> Result<Self, String> {
        let mut references = Self::default();
        for (uri, bytes) in entries {
            if references.entries.len() == EXTERNAL_REFERENCE_COUNT_LIMIT {
                return Err("SIGNATURE_MEMORY_LIMIT: too many external references".into());
            }
            if !valid_external_reference_uri(uri) || references.entries.insert(uri, bytes).is_some()
            {
                return Err(
                    "SIGNATURE_INVALID_INPUT: invalid or duplicate external reference URI".into(),
                );
            }
            references.retained_bytes = references.retained_bytes.saturating_add(bytes.len());
            if references.retained_bytes > EXTERNAL_REFERENCE_BYTE_LIMIT {
                return Err(
                    "SIGNATURE_MEMORY_LIMIT: external references exceed their byte budget".into(),
                );
            }
        }
        Ok(references)
    }

    /// Return the total number of bytes in the supplied payloads.
    pub fn retained_bytes(&self) -> usize {
        self.retained_bytes
    }
}

pub(crate) struct ArchiveReferences<'data> {
    parts: &'data BTreeMap<String, Vec<u8>>,
    content: &'data ContentTypes,
    ids: &'data BTreeMap<String, (&'data Element, CanonicalContext)>,
    maximum: usize,
    signature_part: &'data str,
    document: (&'data Element, &'data str),
    bases: &'data XmlBaseIndex,
    external: &'data ExternalReferences<'data>,
    external_work: &'data Cell<usize>,
    distributed: Option<&'data DistributedProperties<'data>>,
}

impl ArchiveReferences<'_> {
    pub(crate) fn signature_part(&self) -> &str {
        self.signature_part
    }

    pub(crate) fn resource_location<'uri>(
        &self,
        owner: &Element,
        path: &'uri str,
    ) -> Result<Cow<'uri, str>, String> {
        // A root-qualified OPC coverage reference identifies its package part
        // by an explicit content-type assertion.
        if path.starts_with('/') && !path.starts_with("//") && path.contains("?ContentType=") {
            return Ok(Cow::Borrowed(path));
        }
        self.bases.resolve(owner, path)
    }

    fn reference_key(&self, owner: &Element) -> Result<String, String> {
        let uri = reference_uri(owner)?;
        if uri.is_empty() || uri.starts_with('#') {
            return Ok(uri.to_owned());
        }
        if let Some((resource, fragment)) = uri.split_once('#') {
            let resource = self.resource_location(owner, resource)?;
            return Ok(format!("{resource}#{fragment}"));
        }
        self.resource_location(owner, uri).map(Cow::into_owned)
    }

    pub(crate) fn qualifying_properties_source(
        &self,
        uri: &str,
    ) -> Result<(String, &str, bool), String> {
        if let Ok(part) = distributed::opc_part(self.signature_part, uri) {
            if self.parts.contains_key(&part) {
                let source = opc_signature_parts::part_xml(self.parts, &part)?;
                return Ok((part, source, false));
            }
        }
        let source = self.external_octets(uri)?;
        if source.len() > self.maximum {
            return Err(
                "SIGNATURE_MEMORY_LIMIT: detached properties exceed their byte budget".into(),
            );
        }
        let xml = std::str::from_utf8(source)
            .map_err(|_| "SIGNATURE_INVALID_XML: detached qualifying properties are not UTF-8")?;
        Ok((uri.to_owned(), xml, true))
    }

    fn external_octets(&self, uri: &str) -> Result<&[u8], String> {
        if !valid_external_reference_uri(uri) {
            return Err(format!("SIGNATURE_UNSUPPORTED_EXTERNAL_REFERENCE: {uri}"));
        }
        let bytes = self.external.entries.get(uri).copied().ok_or_else(|| {
            format!("SIGNATURE_EXTERNAL_REFERENCE: missing supplied bytes for {uri}")
        })?;
        let remaining = self
            .external_work
            .get()
            .checked_sub(bytes.len().saturating_add(uri.len()))
            .ok_or("SIGNATURE_MEMORY_LIMIT: detached reference work exceeds its budget")?;
        self.external_work.set(remaining);
        Ok(bytes)
    }

    pub(crate) fn working_budget(&self) -> usize {
        self.maximum
    }

    pub(crate) fn distributed(&self) -> Option<&DistributedProperties<'_>> {
        self.distributed
    }

    fn detached_target(
        &self,
        reference: &Element,
        uri: &str,
    ) -> Result<Option<(&Element, CanonicalContext)>, String> {
        if !opc_signature_xades::signed_properties_reference(reference)
            || uri.starts_with('#')
            || !uri.contains('#')
        {
            return Ok(None);
        }
        let (location, fragment) = distributed::bare_pointer(uri)?;
        let location = self.resource_location(reference, location)?;
        let package_location = location
            .split_once("?ContentType=")
            .filter(|(part, _)| distributed::opc_part(self.signature_part, part).is_ok());
        let path = if let Some((part, expected_type)) = package_location {
            let resolved = distributed::opc_part(self.signature_part, part)?;
            if self.content.for_part(&resolved)? != expected_type {
                return Err(format!("SIGNATURE_CONTENT_TYPE_CHANGED: {resolved}"));
            }
            if !self.parts.contains_key(&resolved) {
                return Err(format!("SIGNATURE_MISSING_PART: {resolved}"));
            }
            format!("{part}#{fragment}")
        } else {
            // Surface an absent detached file as an actionable reference before
            // testing whether its SignedProperties belongs to this signature.
            self.qualifying_properties_source(&location)?;
            format!("{location}#{fragment}")
        };
        self.distributed.ok_or("SIGNATURE_INVALID_XADES_REFERENCE: detached SignedProperties has no qualifying reference")?
            .detached_signed_properties(self.signature_part, &path)
            .map(Some)
    }

    fn checked_reference_payload(
        &self,
        reference: &Element,
    ) -> Result<ReferencePayload<'_>, String> {
        self.reference_data(
            reference,
            opc_signature_xml::C14N,
            &BTreeSet::new(),
            self.maximum,
        )
    }

    pub(crate) fn canonical_target(
        &self,
        fragment: &str,
        expected: &Element,
        algorithm: &str,
        prefixes: &BTreeSet<String>,
    ) -> Result<Vec<u8>, String> {
        let (node, context) = self
            .ids
            .get(fragment)
            .filter(|(node, _)| std::ptr::eq(*node, expected))
            .ok_or(
                "SIGNATURE_INVALID_XADES_REFERENCE: Include does not identify the required node",
            )?;
        opc_signature_xml::canonicalize_element(node, context, algorithm, prefixes, self.maximum)
    }

    pub(crate) fn directly_references(&self, signed_info: &Element, node: &Element) -> bool {
        signed_info.children.iter().any(|reference| {
            reference.is(XMLDSIG_NAMESPACE, "Reference")
                && reference
                    .attribute_ns("", "URI")
                    .and_then(|uri| match transforms::same_document(uri) {
                        Ok(Some(SameDocument::Element { id, indexes, .. })) => {
                            self.selected_element(id.as_deref(), &indexes, uri).ok()
                        }
                        _ => None,
                    })
                    .is_some_and(|(target, _)| std::ptr::eq(target, node))
        })
    }

    fn selected_element(
        &self,
        id: Option<&str>,
        indexes: &[usize],
        uri: &str,
    ) -> Result<(&Element, Cow<'_, CanonicalContext>), String> {
        let (node, context) = if let Some(id) = id {
            let (node, context) = self.ids.get(id)
                .ok_or_else(|| format!("SIGNATURE_MISSING_REFERENCE: {uri}"))?;
            (*node, Cow::Borrowed(context))
        } else {
            (self.document.0, Cow::Owned(CanonicalContext::default()))
        };
        if indexes.is_empty() {
            return Ok((node, context));
        }
        let (node, context) = transforms::element_path(node, context.into_owned(), indexes)?;
        Ok((node, Cow::Owned(context)))
    }

    /// Reproduce an early XAdES HashDataInfo transform over the same URI.
    pub(crate) fn hash_data_input(
        &self,
        entry: &Element,
        expected_uri: &str,
        expected_reference: Option<&Element>,
    ) -> Result<Cow<'_, [u8]>, String> {
        if entry.attribute_ns("", "uri") != Some(expected_uri)
            || !entry.text.trim().is_empty()
            || entry
                .children
                .iter()
                .any(|child| !child.is(XMLDSIG_NAMESPACE, "Transforms"))
        {
            return Err("SIGNATURE_INVALID_XADES_REFERENCE: invalid HashDataInfo target".into());
        }
        let actual = self.reference_uri_payload(
            entry,
            expected_uri,
            transforms::reference_transforms(entry)?,
            opc_signature_xml::C14N,
            &BTreeSet::new(),
            self.maximum,
        )?;
        if let Some(reference) = expected_reference {
            let expected = self.checked_reference_payload(reference)?;
            if expected.bytes != actual.bytes {
                return Err("SIGNATURE_INVALID_XADES_REFERENCE: HashDataInfo differs from the signed reference".into());
            }
        }
        Ok(actual.bytes)
    }

    pub(crate) fn feed(
        &self,
        signed_info: &Element,
        algorithm: &str,
        prefixes: &BTreeSet<String>,
        write: &mut dyn FnMut(&[u8]),
    ) -> Result<(), String> {
        let mut remaining = self.maximum;
        let mut seen = BTreeSet::new();
        for reference in signed_info
            .children
            .iter()
            .filter(|node| node.is(XMLDSIG_NAMESPACE, "Reference"))
        {
            let uri = self.reference_key(reference)?;
            if !seen.insert(uri) {
                return Err("SIGNATURE_INVALID_XML: duplicate archive reference URI".into());
            }
            let bytes = self.archive_reference_bytes(reference, algorithm, prefixes, remaining)?;
            remaining = remaining
                .checked_sub(bytes.len())
                .ok_or("SIGNATURE_TIMESTAMP_BUDGET: archive references exceed hashing budget")?;
            write(&bytes);
        }
        Ok(())
    }

    pub(crate) fn archive_reference_bytes(
        &self,
        reference: &Element,
        algorithm: &str,
        prefixes: &BTreeSet<String>,
        remaining: usize,
    ) -> Result<Cow<'_, [u8]>, String> {
        self.reference_data(reference, algorithm, prefixes, remaining)
            .map(|payload| payload.bytes)
    }

    fn reference_data(
        &self,
        reference: &Element,
        algorithm: &str,
        prefixes: &BTreeSet<String>,
        maximum: usize,
    ) -> Result<ReferencePayload<'_>, String> {
        let uri = reference_uri(reference)?;
        let transforms = transforms::reference_transforms(reference)?;
        if let Some((node, context)) = self.detached_target(reference, uri)? {
            let bytes = transforms::node_set(
                NodeSet {
                    root: node,
                    node,
                    context: &context,
                    source_document: None,
                    comments: false,
                },
                transforms,
                Some((self.document.0, reference)),
                algorithm,
                prefixes,
                maximum,
            )?;
            return Ok(ReferencePayload {
                bytes: Cow::Owned(bytes),
                part: None,
                relationships: BTreeSet::new(),
                authenticated_node: transforms::preserves_xml(transforms).then_some(node),
            });
        }
        self.reference_uri_payload(reference, uri, transforms, algorithm, prefixes, maximum)
    }

    fn reference_uri_payload(
        &self,
        owner: &Element,
        uri: &str,
        transforms: &[Element],
        algorithm: &str,
        prefixes: &BTreeSet<String>,
        maximum: usize,
    ) -> Result<ReferencePayload<'_>, String> {
        let (root, source) = self.document;
        let origin = (root, owner);
        let Some(target) = transforms::same_document(uri)? else {
            let (location, fragment) = uri
                .split_once('#')
                .map_or((uri, None), |(location, fragment)| {
                    (location, Some(fragment))
                });
            let location = self.resource_location(owner, location)?;
            if location.starts_with('/') && !location.starts_with("//") {
                if let Some(fragment) = fragment {
                    let (_, source) =
                        package_reference_part(&location, self.parts, self.content, maximum)?;
                    let bytes = transforms::detached_fragment(
                        source,
                        &format!("#{fragment}"),
                        transforms,
                        origin,
                        algorithm,
                        prefixes,
                        maximum,
                    )?;
                    return Ok(ReferencePayload {
                        bytes: Cow::Owned(bytes),
                        part: None,
                        relationships: BTreeSet::new(),
                        authenticated_node: None,
                    });
                }
                return package_reference_payload(
                    &location,
                    transforms,
                    self.parts,
                    self.content,
                    origin,
                    maximum,
                );
            }
            let source = self.external_octets(&location)?;
            let bytes = if let Some(fragment) = fragment {
                let fragment_uri = format!("#{fragment}");
                Cow::Owned(transforms::detached_fragment(
                    source,
                    &fragment_uri,
                    transforms,
                    origin,
                    algorithm,
                    prefixes,
                    maximum,
                )?)
            } else {
                transforms::octets(Cow::Borrowed(source), transforms, Some(origin), maximum)?
            };
            return Ok(ReferencePayload {
                bytes,
                part: None,
                relationships: BTreeSet::new(),
                authenticated_node: None,
            });
        };
        let default_context = CanonicalContext::default();
        let selected_context;
        let input = match target {
            SameDocument::Whole { comments } => NodeSet {
                root,
                node: root,
                context: &default_context,
                source_document: Some(source),
                comments,
            },
            SameDocument::Element {
                id,
                indexes,
                comments,
            } => {
                let (node, context) = self.selected_element(id.as_deref(), &indexes, uri)?;
                selected_context = context;
                NodeSet {
                    root,
                    node,
                    context: &selected_context,
                    source_document: None,
                    comments,
                }
            }
        };
        let authenticated_node = (input.source_document.is_none()
            && transforms::preserves_xml(transforms))
        .then_some(input.node);
        let bytes = transforms::node_set(
            input,
            transforms,
            Some(origin),
            algorithm,
            prefixes,
            maximum,
        )?;
        Ok(ReferencePayload {
            bytes: Cow::Owned(bytes),
            part: None,
            relationships: BTreeSet::new(),
            authenticated_node,
        })
    }
}

fn reference_uri(reference: &Element) -> Result<&str, String> {
    reference
        .attribute_ns("", "URI")
        .ok_or_else(|| "SIGNATURE_INVALID_XML: Reference lacks URI".into())
}

pub(crate) fn missing_external_location(error: &str) -> Option<&str> {
    error.strip_prefix("SIGNATURE_EXTERNAL_REFERENCE: missing supplied bytes for ")
}

fn package_reference_part<'a>(
    uri: &str,
    parts: &'a BTreeMap<String, Vec<u8>>,
    content_types: &ContentTypes,
    maximum: usize,
) -> Result<(String, &'a [u8]), String> {
    let (part_uri, query) = uri
        .split_once('?')
        .ok_or("SIGNATURE_INVALID_XML: OPC reference lacks its content type")?;
    let expected_type = query
        .strip_prefix("ContentType=")
        .ok_or("SIGNATURE_INVALID_XML: invalid OPC content-type query")?;
    let part = opc_signature_parts::decode_part_uri(part_uri)?;
    if content_types.for_part(&part)? != expected_type {
        return Err(format!("SIGNATURE_CONTENT_TYPE_CHANGED: {part}"));
    }
    let source = parts
        .get(&part)
        .ok_or_else(|| format!("SIGNATURE_MISSING_PART: {part}"))?;
    if source.len() > maximum {
        return Err("SIGNATURE_MEMORY_LIMIT: referenced part exceeds its budget".into());
    }
    Ok((part, source))
}

fn package_reference_payload<'a>(
    uri: &str,
    transforms: &[Element],
    parts: &'a BTreeMap<String, Vec<u8>>,
    content_types: &ContentTypes,
    origin: (&Element, &Element),
    maximum: usize,
) -> Result<ReferencePayload<'a>, String> {
    let (part, source) = package_reference_part(uri, parts, content_types, maximum)?;
    if transforms.is_empty() {
        return Ok(ReferencePayload {
            bytes: Cow::Borrowed(source),
            part: Some(part),
            relationships: BTreeSet::new(),
            authenticated_node: None,
        });
    }
    let first = opc_signature_parts::required_attribute(&transforms[0], "Algorithm")?;
    if first == opc_signature_parts::RELATIONSHIP_TRANSFORM {
        if content_types.for_part(&part)? != opc_signature_parts::RELATIONSHIPS_CONTENT_TYPE
            || transforms.len() != 2
        {
            return Err("SIGNATURE_UNSUPPORTED_TRANSFORM: relationship transform requires a relationship part and C14N".into());
        }
        let algorithm = opc_signature_parts::required_attribute(&transforms[1], "Algorithm")?;
        opc_signature_xml::Canonicalization::from_algorithm(algorithm)?;
        if !transforms[1].children.is_empty() {
            return Err("SIGNATURE_UNSUPPORTED_TRANSFORM: relationship C14N parameters".into());
        }
        let mut selected_ids = BTreeSet::new();
        let mut selected_types = BTreeSet::new();
        for selector in &transforms[0].children {
            if selector.is(
                opc_signature_parts::SIGNATURE_NAMESPACE,
                "RelationshipReference",
            ) {
                selected_ids
                    .insert(opc_signature_parts::required_attribute(selector, "SourceId")?.into());
            } else if selector.is(
                opc_signature_parts::SIGNATURE_NAMESPACE,
                "RelationshipsGroupReference",
            ) {
                selected_types.insert(
                    opc_signature_parts::required_attribute(selector, "SourceType")?.into(),
                );
            } else {
                return Err(
                    "SIGNATURE_UNSUPPORTED_TRANSFORM: invalid relationship selector".into(),
                );
            }
        }
        let (bytes, relationships) = opc_signature_parts::relationship_transform(
            opc_signature_parts::part_xml(parts, &part)?,
            &selected_ids,
            &selected_types,
            algorithm,
            maximum,
        )?;
        return Ok(ReferencePayload {
            bytes: Cow::Owned(bytes),
            part: Some(part),
            relationships,
            authenticated_node: None,
        });
    }
    let bytes = transforms::octets(Cow::Borrowed(source), transforms, Some(origin), maximum)?;
    Ok(ReferencePayload {
        bytes,
        part: transforms::preserves_xml(transforms).then_some(part),
        relationships: BTreeSet::new(),
        authenticated_node: None,
    })
}

fn same_digest(expected: &[u8], actual: &[u8]) -> bool {
    expected.len() == actual.len()
        && expected
            .iter()
            .zip(actual)
            .fold(0_u8, |difference, (left, right)| {
                difference | (left ^ right)
            })
            == 0
}

fn collect_manifests<'a>(node: &'a Element, result: &mut Vec<&'a Element>) {
    if node.is(XMLDSIG_NAMESPACE, "Manifest") {
        result.push(node);
    }
    for child in &node.children {
        collect_manifests(child, result);
    }
}

fn metadata_value(node: &Element, namespace: &str, name: &str) -> Option<String> {
    if node.is(namespace, name) && node.children.is_empty() && node.text.len() <= 4096 {
        return Some(node.text.clone());
    }
    node.children
        .iter()
        .find_map(|child| metadata_value(child, namespace, name))
}

fn verify_references(
    root: &Element,
    archive: &ArchiveReferences<'_>,
    report: &mut SignatureReport,
) -> Result<BTreeSet<*const Element>, String> {
    let parts = archive.parts;
    let content = archive.content;
    let signed_info = one_child(root, XMLDSIG_NAMESPACE, "SignedInfo")?;
    let mut pending: Vec<(&Element, &str)> = signed_info
        .children
        .iter()
        .filter(|node| node.is(XMLDSIG_NAMESPACE, "Reference"))
        .map(|node| (node, "signedInfo"))
        .collect();
    if pending.is_empty() {
        return Err("SIGNATURE_INVALID_XML: SignedInfo lacks references".into());
    }
    let mut covered = BTreeSet::new();
    let mut covered_relationships = BTreeMap::<String, BTreeSet<String>>::new();
    let mut seen_manifests = BTreeSet::new();
    let mut seen_references = BTreeSet::new();
    let mut authenticated_properties = BTreeSet::new();
    while let Some((reference, scope)) = pending.pop() {
        if report.references.len() >= opc_signature_parts::MAXIMUM_REFERENCES {
            return Err("SIGNATURE_MEMORY_LIMIT: reference count exceeds its budget".into());
        }
        let uri = reference.attribute_ns("", "URI").unwrap_or("").to_string();
        let checked = (|| {
            if !seen_references.insert((scope, archive.reference_key(reference)?)) {
                return Err("SIGNATURE_INVALID_XML: duplicate reference URI".into());
            }
            let method = one_child(reference, XMLDSIG_NAMESPACE, "DigestMethod")?;
            let digest = DigestAlgorithm::from_uri(opc_signature_parts::required_attribute(
                method,
                "Algorithm",
            )?)?;
            let expected = decode_base64(
                &one_child(reference, XMLDSIG_NAMESPACE, "DigestValue")?.text,
                128,
            )?;
            let payload = archive.checked_reference_payload(reference)?;
            if opc_signature_xades::signed_properties_reference(reference)
                && (scope != "signedInfo"
                    || !payload.authenticated_node.is_some_and(|node| {
                        opc_signature_xades::matches_signed_properties(reference, node)
                    }))
            {
                return Err("SIGNATURE_INVALID_XADES_REFERENCE: SignedProperties must be a typed SignedInfo node reference".into());
            }
            if !same_digest(&expected, &digest.digest(&payload.bytes)) {
                return Err(format!("SIGNATURE_DIGEST_MISMATCH: {uri}"));
            }
            Ok(payload)
        })();
        match checked {
            Ok(payload) => {
                if let Some(part) = payload.part {
                    if content.for_part(&part)? == opc_signature_parts::RELATIONSHIPS_CONTENT_TYPE {
                        let selected = if payload.relationships.is_empty()
                            && optional_child(reference, XMLDSIG_NAMESPACE, "Transforms")?.is_none()
                        {
                            opc_signature_parts::relationships(opc_signature_parts::part_xml(
                                parts, &part,
                            )?)?
                            .into_iter()
                            .map(|entry| entry.id)
                            .collect()
                        } else {
                            payload.relationships
                        };
                        covered_relationships
                            .entry(part.clone())
                            .or_default()
                            .extend(selected);
                    }
                    covered.insert(part);
                }
                if let Some(node) = payload.authenticated_node {
                    if scope == "signedInfo"
                        && opc_signature_xades::matches_signed_properties(reference, node)
                    {
                        authenticated_properties.insert(std::ptr::from_ref(node));
                    }
                    let mut manifests = Vec::new();
                    collect_manifests(node, &mut manifests);
                    for manifest in manifests {
                        // Pointer identity is internal to this immutable parsed tree.
                        if seen_manifests.insert(std::ptr::from_ref(manifest)) {
                            for reference in &manifest.children {
                                if !reference.is(XMLDSIG_NAMESPACE, "Reference") {
                                    return Err(
                                        "SIGNATURE_INVALID_XML: invalid Manifest child".into()
                                    );
                                }
                                pending.push((reference, "manifest"));
                            }
                        }
                    }
                    report.signing_time = report.signing_time.take().or_else(|| {
                        metadata_value(node, opc_signature_parts::SIGNATURE_NAMESPACE, "Value")
                    });
                    report.purpose = report.purpose.take().or_else(|| {
                        metadata_value(node, OFFICE_SIGNATURE_NAMESPACE, "SignatureComments")
                    });
                }
                report.references.push(ReferenceReport {
                    uri,
                    scope: scope.into(),
                    digest_valid: true,
                    error: None,
                });
            }
            Err(error) => report.references.push(ReferenceReport {
                uri,
                scope: scope.into(),
                digest_valid: false,
                error: Some(error),
            }),
        }
    }
    for name in parts.keys() {
        if opc_signature_parts::excluded_from_content_signature(name, content)? {
            continue;
        }
        if content.for_part(name)? == opc_signature_parts::RELATIONSHIPS_CONTENT_TYPE {
            opc_signature_parts::relationship_source(name)?;
            for entry in
                opc_signature_parts::relationships(opc_signature_parts::part_xml(parts, name)?)?
            {
                if opc_signature_parts::relationship_needs_signature(&entry)
                    && !covered_relationships
                        .get(name)
                        .is_some_and(|selected| selected.contains(&entry.id))
                {
                    report
                        .unsigned_relationships
                        .push(format!("{name}#{}", entry.id));
                }
            }
        } else if !covered.contains(name) {
            report.unsigned_parts.push(name.clone());
        }
    }
    report.integrity_valid = report
        .references
        .iter()
        .all(|reference| reference.digest_valid);
    report.coverage_complete =
        report.unsigned_parts.is_empty() && report.unsigned_relationships.is_empty();
    Ok(authenticated_properties)
}

fn verification_plan(
    part: &str,
    parts: &BTreeMap<String, Vec<u8>>,
    content: &ContentTypes,
    external: &ExternalReferences<'_>,
    external_work: &Cell<usize>,
    maximum: usize,
) -> Result<SignatureVerificationPlan, String> {
    let source = opc_signature_parts::part_xml(parts, part)?;
    if source.len() > maximum {
        return Err("SIGNATURE_MEMORY_LIMIT: signature XML exceeds its budget".into());
    }
    let root = conditional_format_xml::parse(source)?;
    if !root.is(XMLDSIG_NAMESPACE, "Signature") {
        return Err("SIGNATURE_INVALID_XML: root is not XMLDSIG Signature".into());
    }
    let ids = id_nodes(&root)?;
    let bases = XmlBaseIndex::read(&root, maximum)?;
    let signed_info = one_child(&root, XMLDSIG_NAMESPACE, "SignedInfo")?;
    let method = one_child(signed_info, XMLDSIG_NAMESPACE, "CanonicalizationMethod")?;
    let signed_info_bytes = opc_signature_xml::canonicalize_element(
        signed_info,
        &CanonicalContext::default().descend(&root)?,
        opc_signature_parts::required_attribute(method, "Algorithm")?,
        &inclusive_prefixes(method)?,
        maximum,
    )?;
    let signature_method = one_child(signed_info, XMLDSIG_NAMESPACE, "SignatureMethod")?;
    let algorithm = SignatureAlgorithm::parse(opc_signature_parts::required_attribute(
        signature_method,
        "Algorithm",
    )?)?;
    if !signature_method.children.is_empty() {
        return Err(
            "SIGNATURE_UNSUPPORTED_ALGORITHM: unexpected SignatureMethod parameters".into(),
        );
    }
    let signature_node = one_child(&root, XMLDSIG_NAMESPACE, "SignatureValue")?;
    let signature_value = decode_base64(&signature_node.text, 16 * 1024)?;
    if signature_value.is_empty() {
        return Err("SIGNATURE_INVALID_XML: empty SignatureValue".into());
    }
    let key_info = optional_child(&root, XMLDSIG_NAMESPACE, "KeyInfo")?;
    let mut certificates = Vec::new();
    let mut revocation_lists = Vec::new();
    let mut revocation_problems = Vec::new();
    let mut revocation_bytes = 0_usize;
    for data in key_info.into_iter().flat_map(|key_info| &key_info.children) {
        if !data.is(XMLDSIG_NAMESPACE, "X509Data") {
            continue;
        }
        for node in &data.children {
            if node.is(XMLDSIG_NAMESPACE, "X509Certificate") {
                certificates.push(opc_signature_certificate::parse_certificate(
                    &decode_base64(
                        &node.text,
                        opc_signature_certificate::CERTIFICATE_BYTE_LIMIT,
                    )?,
                )?);
                if certificates.len() > 32 {
                    return Err(
                        "SIGNATURE_MEMORY_LIMIT: certificate chain count exceeds its budget".into(),
                    );
                }
            } else if node.is(XMLDSIG_NAMESPACE, "X509CRL") {
                if revocation_lists
                    .len()
                    .saturating_add(revocation_problems.len())
                    >= crate::opc_signature_crl::CRL_COUNT_LIMIT
                {
                    continue;
                }
                let available = maximum
                    .saturating_sub(revocation_bytes)
                    .min(crate::opc_signature_crl::CRL_BYTE_LIMIT);
                match decode_base64(&node.text, available) {
                    Ok(bytes) if !bytes.is_empty() => {
                        revocation_bytes += bytes.len();
                        revocation_lists.push(bytes);
                    }
                    _ => revocation_problems
                        .push("SIGNATURE_INVALID_CRL: malformed X509CRL value".into()),
                }
            }
        }
    }
    let key_info_count = certificates.len();
    let mut report = blank_report(part);
    report.signature_id = root.attribute_ns("", "Id").unwrap_or("").into();
    report.signature_algorithm = Some(algorithm);
    let archive = ArchiveReferences {
        parts,
        content,
        ids: &ids,
        maximum,
        signature_part: part,
        document: (&root, source),
        bases: &bases,
        external,
        external_work,
        distributed: None,
    };
    let distributed = DistributedProperties::read(&root, Some(&archive));
    let archive = ArchiveReferences {
        distributed: Some(&distributed),
        ..archive
    };
    let authenticated_properties = verify_references(&root, &archive, &mut report)?;
    report.missing_external_references = distributed
        .missing_external
        .iter()
        .cloned()
        .chain(
            report
                .references
                .iter()
                .filter_map(|reference| {
                    reference
                        .error
                        .as_deref()
                        .and_then(missing_external_location)
                })
                .map(String::from),
        )
        .collect::<BTreeSet<_>>()
        .into_iter()
        .take(EXTERNAL_REFERENCE_COUNT_LIMIT)
        .collect();
    let signed_properties = distributed.signed_properties(&root)?;
    let authenticated = signed_properties.filter(|node| {
        authenticated_properties.len() == 1
            && authenticated_properties.contains(&std::ptr::from_ref(*node))
    });
    if authenticated.is_none()
        && (signed_properties.is_some() || !authenticated_properties.is_empty())
    {
        report.integrity_valid = false;
        report.errors.push("SIGNATURE_INVALID_XADES_REFERENCE: no authenticated SignedProperties for this signature".into());
    }
    let mut evidence = opc_signature_xades::read(
        &root,
        signature_node,
        maximum.saturating_sub(revocation_bytes),
        Some(&archive),
    );
    let crl_space =
        crate::opc_signature_crl::CRL_COUNT_LIMIT.saturating_sub(revocation_lists.len());
    revocation_lists.extend(evidence.values.revocation_lists.into_iter().take(crl_space));
    if !evidence.values.certificates.is_empty() {
        let mut seen = certificates
            .iter()
            .map(|certificate| certificate.fingerprint_sha256.clone())
            .collect::<BTreeSet<_>>();
        let remaining = 32 - certificates.len();
        certificates.extend(
            evidence
                .values
                .certificates
                .drain(..)
                .filter(|certificate| seen.insert(certificate.fingerprint_sha256.clone()))
                .take(remaining),
        );
    }
    let mut signer_indexes = opc_signature_xades::signer_indexes(authenticated, &certificates)?;
    if signer_indexes.is_none() {
        if key_info_count == 0 {
            return Err(
                "SIGNATURE_INVALID_CERTIFICATE: no authenticated X509Certificate identity".into(),
            );
        }
        if certificates.len() > key_info_count {
            signer_indexes = Some((0..key_info_count).collect());
        }
    }
    if signer_indexes.as_ref().is_some_and(Vec::is_empty) {
        report.errors.push(
            "SIGNATURE_CERTIFICATE_BINDING: no certificate matches the authenticated XAdES signer"
                .into(),
        );
    }
    revocation_problems.extend(evidence.values.problems);
    report.validation_references = evidence.validation_references.status(
        &certificates,
        &revocation_lists,
        &evidence.values.ocsp_responses,
    );
    Ok(SignatureVerificationPlan {
        report,
        signed_info: signed_info_bytes,
        signature_value,
        certificates,
        signer_indexes,
        revocation_lists,
        ocsp_responses: evidence.values.ocsp_responses,
        revocation_problems,
        timestamps: evidence.timestamps,
        timestamp_problems: evidence.timestamp_problems,
        validation_timestamps: evidence.validation_timestamps,
        validation_timestamp_problems: evidence.validation_timestamp_problems,
        timestamp_validation_values: evidence.tsa_values,
    })
}

/// Inspect every real/orphan OPC signature. Malformed signatures become an
/// explicit invalid report, preserving the package and the ability to remove
/// them. No cryptographic/trust success is inferred from XML/DER parsing.
pub fn inspect_package(
    parts: &BTreeMap<String, Vec<u8>>,
    maximum: usize,
) -> Result<Vec<SignatureVerificationPlan>, String> {
    inspect_package_with_external_references(parts, &ExternalReferences::default(), maximum)
}

/// Inspect the original OPC package and any explicitly supplied detached
/// reference payloads. Detached bytes never contribute to OPC part coverage.
pub fn inspect_package_with_external_references(
    parts: &BTreeMap<String, Vec<u8>>,
    external: &ExternalReferences<'_>,
    maximum: usize,
) -> Result<Vec<SignatureVerificationPlan>, String> {
    let content =
        ContentTypes::parse(opc_signature_parts::part_xml(parts, "[Content_Types].xml")?)?;
    let (names, graph_problems) = opc_signature_parts::signature_parts(parts, &content)?;
    let mut result = Vec::new();
    let external_work = Cell::new(maximum.saturating_mul(8));
    for name in names {
        let mut plan =
            match verification_plan(&name, parts, &content, external, &external_work, maximum) {
                Ok(plan) => plan,
                Err(error) => {
                    let mut report = blank_report(&name);
                    report.errors.push(error);
                    SignatureVerificationPlan {
                        report,
                        signed_info: Vec::new(),
                        signature_value: Vec::new(),
                        certificates: Vec::new(),
                        signer_indexes: None,
                        revocation_lists: Vec::new(),
                        ocsp_responses: Vec::new(),
                        revocation_problems: Vec::new(),
                        timestamps: Vec::new(),
                        timestamp_problems: Vec::new(),
                        validation_timestamps: Vec::new(),
                        validation_timestamp_problems: Vec::new(),
                        timestamp_validation_values: ValidationValues::default(),
                    }
                }
            };
        if !graph_problems.is_empty() {
            plan.report.integrity_valid = false;
            plan.report.errors.extend(graph_problems.iter().cloned());
        }
        result.push(plan);
    }
    if result.is_empty() && !graph_problems.is_empty() {
        return Err(format!(
            "SIGNATURE_INVALID_PACKAGE: {}",
            graph_problems.join("; ")
        ));
    }
    Ok(result)
}

#[cfg(test)]
#[path = "opc_signature_tests.rs"]
mod tests;
