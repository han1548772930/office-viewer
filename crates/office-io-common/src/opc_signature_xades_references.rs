//! XAdES-C validation references and XAdES-X timestamp inputs.
//! ETSI TS 101 903 sections 7.4 and 7.5 define the retained bytes and order.

use std::collections::{BTreeMap, BTreeSet};

use serde::Serialize;

use crate::conditional_format_xml::Element;
use crate::opc_signature::{self, ArchiveReferences, XMLDSIG_NAMESPACE};
use crate::opc_signature_certificate::{CertificateInfo, DigestAlgorithm};
use crate::opc_signature_timestamp::{self, TIMESTAMP_INPUT_LIMIT};
use crate::opc_signature_xml::{self, CanonicalContext};

#[derive(Clone, Copy, Debug, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub enum ValidationReferenceStatus {
    Matched,
    Unresolved,
    Invalid,
    Unsupported,
}

#[derive(Debug)]
struct Digest {
    algorithm: DigestAlgorithm,
    expected: Vec<u8>,
}

#[derive(Default, Debug)]
pub(crate) struct ValidationReferences {
    certificates: Option<Vec<Digest>>,
    crls: Option<Vec<Digest>>,
    ocsp: Option<Vec<Digest>>,
    unsupported: bool,
    invalid: bool,
    found: bool,
}

fn bad_reference() -> String {
    "SIGNATURE_INVALID_XADES_REFERENCE: invalid validation data reference".into()
}

fn digest(value: &Element) -> Result<Digest, String> {
    let method = opc_signature::one_child(value, XMLDSIG_NAMESPACE, "DigestMethod")?;
    if !method.children.is_empty() {
        return Err(bad_reference());
    }
    let algorithm = DigestAlgorithm::from_uri(
        method
            .attribute_ns("", "Algorithm")
            .ok_or_else(bad_reference)?,
    )?;
    let value = opc_signature::one_child(value, XMLDSIG_NAMESPACE, "DigestValue")?;
    let expected = opc_signature::decode_base64(&value.text, 64)?;
    if expected.len() != algorithm.byte_length() || !value.children.is_empty() {
        return Err(bad_reference());
    }
    Ok(Digest {
        algorithm,
        expected,
    })
}

fn digests(
    container: &Element,
    namespace: &str,
    entry_name: &str,
    digest_name: &str,
) -> Result<Vec<Digest>, String> {
    if container.children.len() > 128 {
        return Err(bad_reference());
    }
    let mut result = Vec::with_capacity(container.children.len());
    for entry in &container.children {
        if !entry.is(namespace, entry_name) {
            return Err(bad_reference());
        }
        let value = opc_signature::optional_child(entry, namespace, digest_name)?;
        let Some(value) = value else {
            if entry_name == "OCSPRef" {
                return Err(
                    "SIGNATURE_UNSUPPORTED_XADES_REFERENCE: OCSP reference without a digest".into(),
                );
            }
            return Err(bad_reference());
        };
        result.push(digest(value)?);
    }
    Ok(result)
}

fn replace_once(owner: &mut Option<Vec<Digest>>, values: Vec<Digest>) -> Result<(), String> {
    if owner.replace(values).is_some() {
        return Err(bad_reference());
    }
    Ok(())
}

impl ValidationReferences {
    pub(crate) fn read(&mut self, signatures: &Element, namespace: &str) {
        if let Err(error) = self.read_all(signatures, namespace) {
            if error.starts_with("SIGNATURE_UNSUPPORTED_") {
                self.unsupported = true;
            } else {
                self.invalid = true;
            }
        }
    }

    fn read_all(&mut self, signatures: &Element, namespace: &str) -> Result<(), String> {
        if let Some(certificates) =
            opc_signature::optional_child(signatures, namespace, "CompleteCertificateRefs")?
        {
            self.found = true;
            let refs = opc_signature::one_child(certificates, namespace, "CertRefs")?;
            let values = digests(refs, namespace, "Cert", "CertDigest")?;
            replace_once(&mut self.certificates, values)?;
        }
        if let Some(revocation) =
            opc_signature::optional_child(signatures, namespace, "CompleteRevocationRefs")?
        {
            self.found = true;
            let mut crls = Vec::new();
            let mut responses = Vec::new();
            let mut seen = BTreeSet::new();
            for refs in &revocation.children {
                if !seen.insert(refs.name.as_str()) {
                    return Err(bad_reference());
                }
                if refs.is(namespace, "CRLRefs") {
                    crls = digests(refs, namespace, "CRLRef", "DigestAlgAndValue")?;
                } else if refs.is(namespace, "OCSPRefs") {
                    responses = digests(refs, namespace, "OCSPRef", "DigestAlgAndValue")?;
                } else if refs.is(namespace, "OtherRefs") {
                    self.unsupported = true;
                } else {
                    return Err(bad_reference());
                }
            }
            replace_once(&mut self.crls, crls)?;
            replace_once(&mut self.ocsp, responses)?;
        }
        if signatures.children.iter().any(|node| {
            node.is(namespace, "AttributeCertificateRefs")
                || node.is(namespace, "AttributeRevocationRefs")
        }) {
            self.found = true;
            self.unsupported = true;
        }
        Ok(())
    }

    pub(crate) fn status(
        &self,
        certificates: &[CertificateInfo],
        crls: &[Vec<u8>],
        ocsp: &[Vec<u8>],
    ) -> Option<ValidationReferenceStatus> {
        use ValidationReferenceStatus::{Invalid, Matched, Unresolved, Unsupported};
        if self.invalid {
            return Some(Invalid);
        }
        if self.unsupported {
            return Some(Unsupported);
        }
        if !self.found {
            return None;
        }
        let Some((certificate_refs, crl_refs, ocsp_refs)) = self
            .certificates
            .as_ref()
            .zip(self.crls.as_ref())
            .zip(self.ocsp.as_ref())
            .map(|((certificates, crls), ocsp)| (certificates, crls, ocsp))
        else {
            return Some(Unresolved);
        };
        let all = |refs: &[Digest], values: &[&[u8]]| {
            let mut calculated = BTreeMap::<&str, BTreeSet<Vec<u8>>>::new();
            refs.iter().all(|reference| {
                calculated
                    .entry(reference.algorithm.name())
                    .or_insert_with(|| {
                        values
                            .iter()
                            .map(|value| reference.algorithm.digest(value))
                            .collect()
                    })
                    .contains(&reference.expected)
            })
        };
        let certs = certificates
            .iter()
            .map(|certificate| certificate.der.as_slice())
            .collect::<Vec<_>>();
        let crls = crls.iter().map(Vec::as_slice).collect::<Vec<_>>();
        let ocsp = ocsp.iter().map(Vec::as_slice).collect::<Vec<_>>();
        Some(
            if all(certificate_refs, &certs) && all(crl_refs, &crls) && all(ocsp_refs, &ocsp) {
                Matched
            } else {
                Unresolved
            },
        )
    }
}

pub(crate) fn timestamp_xml(
    root: &Element,
    signature_value: &Element,
    signatures: &Element,
    context: &CanonicalContext,
    stamp: &Element,
    namespace: &str,
    includes_signature: bool,
) -> Result<Vec<u8>, String> {
    let is_reference = |node: &Element| {
        [
            "CompleteCertificateRefs",
            "CompleteRevocationRefs",
            "AttributeCertificateRefs",
            "AttributeRevocationRefs",
        ]
        .iter()
        .any(|name| node.is(namespace, name))
    };
    let ordered = signatures
        .children
        .iter()
        .take_while(|node| !std::ptr::eq(*node, stamp))
        .filter(|node| {
            is_reference(node) || includes_signature && node.is(namespace, "SignatureTimeStamp")
        })
        .collect::<Vec<_>>();
    for name in ["CompleteCertificateRefs", "CompleteRevocationRefs"] {
        if ordered
            .iter()
            .filter(|node| node.is(namespace, name))
            .count()
            != 1
        {
            return Err("SIGNATURE_INVALID_XADES_REFERENCE: timestamp requires preceding certificate and revocation references".into());
        }
    }
    let method = opc_signature::optional_child(stamp, XMLDSIG_NAMESPACE, "CanonicalizationMethod")?;
    let (algorithm, prefixes) = if let Some(method) = method {
        (
            method
                .attribute_ns("", "Algorithm")
                .ok_or_else(bad_reference)?,
            opc_signature::inclusive_prefixes(method)?,
        )
    } else {
        (opc_signature_xml::C14N, BTreeSet::new())
    };
    let mut bytes = Vec::new();
    let mut canonicalize = |element, context| -> Result<(), String> {
        let remaining = TIMESTAMP_INPUT_LIMIT.saturating_sub(bytes.len());
        let canonical = opc_signature_xml::canonicalize_element(
            element, context, algorithm, &prefixes, remaining,
        )?;
        bytes.extend(canonical);
        Ok(())
    };
    let root_context = CanonicalContext::default().descend(root)?;
    let includes = stamp
        .children
        .iter()
        .filter(|node| node.is(namespace, "Include"))
        .collect::<Vec<_>>();
    let legacy = stamp
        .children
        .iter()
        .filter(|node| node.is(namespace, "HashDataInfo"))
        .collect::<Vec<_>>();
    if !includes.is_empty() && !legacy.is_empty() {
        return Err(bad_reference());
    }
    if includes_signature {
        canonicalize(signature_value, &root_context)?;
    }
    if includes.is_empty() && legacy.is_empty() {
        for node in ordered {
            canonicalize(node, context)?;
        }
        return Ok(bytes);
    }
    let (references, attribute) = if !includes.is_empty() {
        (includes, "URI")
    } else {
        (legacy, "uri")
    };
    let explicit_signature = attribute == "uri" && includes_signature;
    let mut references = references.into_iter();
    if explicit_signature {
        let reference = references.next().ok_or_else(bad_reference)?;
        if !matches_target(reference, attribute, signature_value) {
            return Err(bad_reference());
        }
    }
    let mut seen = BTreeSet::new();
    for reference in references {
        let node = ordered.iter().find(|candidate| matches_target(reference, attribute, candidate))
            .ok_or("SIGNATURE_UNSUPPORTED_XADES_REFERENCE: timestamp references properties outside its parent")?;
        if !seen.insert(std::ptr::from_ref(*node)) {
            return Err(bad_reference());
        }
        canonicalize(node, context)?;
    }
    if ordered.len() != seen.len() {
        return Err(bad_reference());
    }
    Ok(bytes)
}

fn matches_target(reference: &Element, attribute: &str, target: &Element) -> bool {
    reference.children.is_empty()
        && matches!(
            reference.attribute_ns("", "referencedData"),
            None | Some("false" | "0")
        )
        && reference
            .attribute_ns("", attribute)
            .and_then(|uri| uri.strip_prefix('#'))
            .is_some_and(|id| !id.is_empty() && target.attribute_ns("", "Id") == Some(id))
}

pub(crate) struct ArchiveToken<'data> {
    pub property: &'data Element,
    pub der: &'data [u8],
}

/// Reproduce the ordered input from ETSI TS 101 903 section 8.2.1.
/// With no token, compute a SHA-256 imprint for a new final archive property.
pub(crate) fn archive_digest(
    root: &Element,
    signature_value: &Element,
    qualifying_object: &Element,
    signatures: &Element,
    context: &CanonicalContext,
    existing: Option<ArchiveToken<'_>>,
    archive: &ArchiveReferences<'_>,
) -> Result<Vec<u8>, String> {
    let signed_info = opc_signature::one_child(root, XMLDSIG_NAMESPACE, "SignedInfo")?;
    let key_info = opc_signature::optional_child(root, XMLDSIG_NAMESPACE, "KeyInfo")?;
    let root_context = CanonicalContext::default().descend(root)?;
    let stamp = existing.as_ref().map(|token| token.property);
    let method = stamp
        .map(|stamp| {
            opc_signature::optional_child(stamp, XMLDSIG_NAMESPACE, "CanonicalizationMethod")
        })
        .transpose()?
        .flatten();
    let (algorithm, prefixes) = if let Some(method) = method {
        (
            method
                .attribute_ns("", "Algorithm")
                .ok_or_else(bad_reference)?,
            opc_signature::inclusive_prefixes(method)?,
        )
    } else {
        (opc_signature_xml::C14N, BTreeSet::new())
    };
    let previous = signatures
        .children
        .iter()
        .take_while(|node| stamp.is_none_or(|stamp| !std::ptr::eq(*node, stamp)))
        .collect::<Vec<_>>();
    let references = stamp
        .iter()
        .flat_map(|stamp| &stamp.children)
        .filter(|node| {
            node.name == "Include" && node.namespace.starts_with("http://uri.etsi.org/01903/")
        })
        .collect::<Vec<_>>();
    if stamp.is_some_and(|stamp| {
        stamp
            .children
            .iter()
            .any(|node| node.name == "HashDataInfo")
    }) {
        return Err("SIGNATURE_UNSUPPORTED_XADES_REFERENCE: legacy archive timestamp".into());
    }
    let explicit = !references.is_empty();
    let properties = if !explicit {
        previous
    } else {
        let mut seen = BTreeSet::new();
        let mut nodes = Vec::new();
        for reference in references {
            let node = previous
                .iter()
                .copied()
                .find(|node| matches_target(reference, "URI", node))
                .ok_or("SIGNATURE_UNSUPPORTED_XADES_REFERENCE: distributed archive timestamp")?;
            if !seen.insert(std::ptr::from_ref(node)) {
                return Err(bad_reference());
            }
            nodes.push(node);
        }
        if nodes.len() != previous.len() {
            return Err(bad_reference());
        }
        nodes
    };
    let feed = |write: &mut dyn FnMut(&[u8])| {
        archive.feed(signed_info, algorithm, &prefixes, write)?;
        let mut canonicalize = |node, context, mode| -> Result<(), String> {
            let bytes = opc_signature_xml::canonicalize_element(
                node,
                context,
                mode,
                &prefixes,
                archive.working_budget(),
            )?;
            write(&bytes);
            Ok(())
        };
        for node in [Some(signed_info), Some(signature_value), key_info]
            .into_iter()
            .flatten()
        {
            canonicalize(node, &root_context, algorithm)?;
        }
        let unsigned_mode = if explicit {
            match algorithm {
                opc_signature_xml::C14N_COMMENTS => opc_signature_xml::C14N,
                opc_signature_xml::C14N_11_COMMENTS => opc_signature_xml::C14N_11,
                opc_signature_xml::EXCLUSIVE_C14N_COMMENTS => opc_signature_xml::EXCLUSIVE_C14N,
                other => other,
            }
        } else {
            algorithm
        };
        for node in properties {
            canonicalize(node, context, unsigned_mode)?;
        }
        for node in root.children.iter().filter(|node| {
            node.is(XMLDSIG_NAMESPACE, "Object") && !std::ptr::eq(*node, qualifying_object)
        }) {
            canonicalize(node, &root_context, algorithm)?;
        }
        Ok(())
    };
    match existing {
        Some(token) => opc_signature_timestamp::archive_digest(token.der, feed),
        None => DigestAlgorithm::Sha256.digest_parts(feed),
    }
}
