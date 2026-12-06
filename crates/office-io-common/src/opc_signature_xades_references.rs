//! XAdES-C validation references and XAdES-X timestamp inputs.
//! ETSI TS 101 903 sections 7.4 and 7.5 define the retained bytes and order.

use std::collections::{BTreeMap, BTreeSet};

use serde::Serialize;

use crate::conditional_format_xml::Element;
use crate::opc_signature::{self, ArchiveReferences, XMLDSIG_NAMESPACE};
use crate::opc_signature_certificate::{CertificateInfo, DigestAlgorithm};
use crate::opc_signature_timestamp::{self, TIMESTAMP_INPUT_LIMIT};
use crate::opc_signature_xades::distributed::{self, PropertyGroup};
use crate::opc_signature_xades::{XADES, XADES_111, XADES_122};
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
    pub der: Option<&'data [u8]>,
}

pub(crate) struct ArchiveDigest {
    pub bytes: Vec<u8>,
    pub preceding_stamps: Vec<(usize, usize)>,
}

/// Reconstruct the archived bytes using the same reference and canonicalization
/// rules as ETSI TS 101 903 v1.4.2 sections 8.2.1 and 8.2.2.
pub(crate) fn archive_digest(
    root: &Element,
    signature_value: &Element,
    group: &PropertyGroup<'_>,
    groups: &[PropertyGroup<'_>],
    existing: Option<ArchiveToken<'_>>,
    archive: &ArchiveReferences<'_>,
) -> Result<ArchiveDigest, String> {
    let signed_info = opc_signature::one_child(root, XMLDSIG_NAMESPACE, "SignedInfo")?;
    let key_info = opc_signature::optional_child(root, XMLDSIG_NAMESPACE, "KeyInfo")?;
    let root_context = CanonicalContext::default().descend(root)?;
    let stamp = existing.as_ref().map(|token| token.property);
    if let Some(token) = &existing {
        if token.property.is(XADES_111, "ArchiveTimeStamp") && token.der.is_some() {
            let bytes =
                hash_data_archive(root, signed_info, signature_value, group, token, archive)?;
            let preceding = group
                .signatures
                .children
                .iter()
                .take_while(|node| !std::ptr::eq(*node, token.property));
            return Ok(ArchiveDigest {
                bytes,
                preceding_stamps: stamp_locations(groups, preceding),
            });
        }
        if token.property.children.iter().any(|node| {
            node.name == "HashDataInfo"
                || node.name == "Include"
                    && !node.is(XADES, "Include")
                    && !(token.property.is(XADES_122, "ArchiveTimeStamp")
                        && node.is(XADES_122, "Include"))
        }) {
            return Err(bad_reference());
        }
    }
    let legacy = stamp.is_some_and(|stamp| stamp.is(XADES, "ArchiveTimeStamp"));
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
    if let Some(token) = &existing {
        if token.property.is(XADES_122, "ArchiveTimeStamp") {
            return include_archive_v122(
                root,
                signed_info,
                signature_value,
                key_info,
                group,
                groups,
                token,
                archive,
                algorithm,
                &prefixes,
            );
        }
    }
    let eligible = |node: &Element| !legacy || legacy_archive_property(node);
    let own_previous = group
        .signatures
        .children
        .iter()
        .take_while(|node| stamp.is_none_or(|stamp| !std::ptr::eq(*node, stamp)))
        .filter(|node| eligible(node))
        .collect::<Vec<_>>();
    let references = stamp
        .iter()
        .flat_map(|stamp| &stamp.children)
        .filter(|node| node.is(XADES, "Include"))
        .collect::<Vec<_>>();
    let explicit = !references.is_empty();
    let properties = if !explicit {
        own_previous
            .iter()
            .map(|&node| (node, &group.context))
            .collect::<Vec<_>>()
    } else {
        distributed_targets(&references, group, groups, &own_previous, eligible, stamp)?
    };
    if legacy
        && !["CertificateValues", "RevocationValues"]
            .iter()
            .all(|name| properties.iter().any(|(node, _)| node.is(XADES, name)))
    {
        return Err(
            "SIGNATURE_INVALID_XADES_REFERENCE: legacy archive lacks required validation values"
                .into(),
        );
    }
    let preceding_stamps = if existing.as_ref().is_some_and(|token| token.der.is_some()) {
        stamp_locations(groups, properties.iter().map(|(node, _)| *node))
    } else {
        Vec::new()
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
            opc_signature_xml::without_comments(algorithm)
        } else {
            algorithm
        };
        for (node, context) in properties {
            canonicalize(node, context, unsigned_mode)?;
        }
        for node in root.children.iter().filter(|node| {
            node.is(XMLDSIG_NAMESPACE, "Object")
                && !std::ptr::eq(*node, group.object)
                && (!legacy || !archive.directly_references(signed_info, node))
        }) {
            canonicalize(node, &root_context, algorithm)?;
        }
        Ok(())
    };
    let bytes = match existing {
        Some(ArchiveToken { der: Some(der), .. }) => {
            opc_signature_timestamp::archive_digest(der, feed)
        }
        _ => DigestAlgorithm::Sha256.digest_parts(feed),
    }?;
    Ok(ArchiveDigest {
        bytes,
        preceding_stamps,
    })
}

fn stamp_locations<'data>(
    groups: &[PropertyGroup<'_>],
    nodes: impl Iterator<Item = &'data Element>,
) -> Vec<(usize, usize)> {
    let stamps = nodes
        .filter(|node| {
            matches!(
                node.name.as_str(),
                "ArchiveTimeStamp"
                    | "ArchiveTimeStampV2"
                    | "SigAndRefsTimeStamp"
                    | "RefsOnlyTimeStamp"
            ) && crate::opc_signature_xades::XADES_NAMESPACES.contains(&node.namespace.as_str())
        })
        .map(std::ptr::from_ref)
        .collect::<BTreeSet<_>>();
    if stamps.is_empty() {
        return Vec::new();
    }
    let mut locations = Vec::new();
    for (group_index, group) in groups.iter().enumerate() {
        for (property_index, property) in group.signatures.children.iter().enumerate() {
            if stamps.contains(&std::ptr::from_ref(property)) {
                locations.push((group_index, property_index));
            }
        }
    }
    locations
}

fn distributed_targets<'tree>(
    references: &[&Element],
    owner: &'tree PropertyGroup<'_>,
    groups: &'tree [PropertyGroup<'_>],
    own_previous: &[&Element],
    eligible: impl Fn(&Element) -> bool,
    stamp: Option<&Element>,
) -> Result<Vec<(&'tree Element, &'tree CanonicalContext)>, String> {
    if references.len() > 1024 {
        return Err("SIGNATURE_TIMESTAMP_BUDGET: too many distributed archive targets".into());
    }
    let mut seen = BTreeSet::new();
    let mut selected = Vec::with_capacity(references.len());
    for reference in references {
        if !reference.children.is_empty()
            || !reference.text.trim().is_empty()
            || reference
                .attribute_ns(opc_signature_xml::XML_NAMESPACE, "base")
                .is_some()
            || !matches!(
                reference.attribute_ns("", "referencedData"),
                None | Some("false" | "0")
            )
        {
            return Err(bad_reference());
        }
        let uri = reference
            .attribute_ns("", "URI")
            .ok_or_else(bad_reference)?;
        let (path, id) = distributed::bare_pointer(uri)?;
        let mut matching = None;
        for group in groups
            .iter()
            .filter(|group| std::ptr::eq(owner.object, group.object))
        {
            if !owner.document.resolves(path, group.document) {
                continue;
            }
            if !path.is_empty() {
                let declared_path = group.reference_path.or_else(|| {
                    owner
                        .properties
                        .attribute_ns("", "Target")
                        .and_then(|target| target.split_once('#').map(|(path, _)| path))
                });
                if declared_path != Some(path) {
                    continue;
                }
            }
            let siblings = group.signatures.children.iter().take_while(|node| {
                !std::ptr::eq(owner.signatures, group.signatures)
                    || stamp.is_none_or(|stamp| !std::ptr::eq(*node, stamp))
            });
            for node in
                siblings.filter(|node| eligible(node) && distributed::element_id(node) == Some(id))
            {
                if matching.replace((node, &group.context)).is_some() {
                    return Err(bad_reference());
                }
            }
        }
        let target = matching.ok_or_else(bad_reference)?;
        if !seen.insert(std::ptr::from_ref(target.0)) {
            return Err(bad_reference());
        }
        selected.push(target);
    }
    if own_previous
        .iter()
        .any(|node| !seen.contains(&std::ptr::from_ref(*node)))
    {
        return Err(bad_reference());
    }
    Ok(selected)
}

/// ETSI TS 101 903 v1.2.2 sections 7.1.4 and 7.7 list every input explicitly.
fn include_archive_v122(
    root: &Element,
    signed_info: &Element,
    signature_value: &Element,
    key_info: Option<&Element>,
    group: &PropertyGroup<'_>,
    groups: &[PropertyGroup<'_>],
    token: &ArchiveToken<'_>,
    archive: &ArchiveReferences<'_>,
    algorithm: &str,
    prefixes: &BTreeSet<String>,
) -> Result<ArchiveDigest, String> {
    let entries = token
        .property
        .children
        .iter()
        .take_while(|node| node.is(XADES_122, "Include"))
        .collect::<Vec<_>>();
    if entries.len() > 1024 {
        return Err("SIGNATURE_TIMESTAMP_BUDGET: too many v1.2.2 archive targets".into());
    }
    if entries.is_empty()
        || token.property.children[entries.len()..].iter().any(|node| {
            !node.is(XMLDSIG_NAMESPACE, "CanonicalizationMethod")
                && !node.is(XADES_122, "EncapsulatedTimeStamp")
        })
    {
        return Err(bad_reference());
    }
    let signed_references = signed_info
        .children
        .iter()
        .filter(|node| node.is(XMLDSIG_NAMESPACE, "Reference"))
        .collect::<Vec<_>>();
    let signature_nodes = [Some(signed_info), Some(signature_value), key_info]
        .into_iter()
        .flatten()
        .collect::<Vec<_>>();
    let objects = root
        .children
        .iter()
        .filter(|node| {
            node.is(XMLDSIG_NAMESPACE, "Object") && !archive.directly_references(signed_info, node)
        })
        .collect::<Vec<_>>();
    if group.reference_path.is_none()
        && objects.iter().any(|node| std::ptr::eq(*node, group.object))
    {
        return Err("SIGNATURE_UNSUPPORTED_XADES_REFERENCE: an untransformed archive cannot cover its own XML object".into());
    }
    let unsigned_start = signed_references.len() + signature_nodes.len();
    let unsigned_end = entries
        .len()
        .checked_sub(objects.len())
        .filter(|&end| end >= unsigned_start)
        .ok_or_else(bad_reference)?;
    if signed_references.is_empty() {
        return Err(bad_reference());
    }
    let eligible = |node: &Element| {
        node.namespace == XADES_122 && v122_unsigned_position(&node.name).is_some()
    };
    let local = group
        .signatures
        .children
        .iter()
        .take_while(|node| !std::ptr::eq(*node, token.property))
        .filter(|node| eligible(node))
        .collect::<Vec<_>>();
    let properties = distributed_targets(
        &entries[unsigned_start..unsigned_end],
        group,
        groups,
        &local,
        eligible,
        Some(token.property),
    )?;
    if !properties.windows(2).all(|pair| {
        v122_unsigned_position(&pair[0].0.name) <= v122_unsigned_position(&pair[1].0.name)
    }) || !["CertificateValues", "RevocationValues"]
        .iter()
        .all(|name| {
            properties
                .iter()
                .filter(|(node, _)| node.is(XADES_122, name))
                .count()
                == 1
        })
    {
        return Err(bad_reference());
    }
    let preceding_stamps = stamp_locations(groups, properties.iter().map(|(node, _)| *node));
    let node_algorithm = opc_signature_xml::without_comments(algorithm);
    let der = token.der.ok_or_else(bad_reference)?;
    let bytes = opc_signature_timestamp::archive_digest(der, |write| {
        let mut remaining = archive.working_budget();
        for (reference, entry) in signed_references.iter().zip(&entries) {
            let id = include_signature_fragment(entry, group, archive, true)?;
            if distributed::element_id(reference) != Some(id) {
                return Err(bad_reference());
            }
            let data =
                archive.archive_reference_bytes(reference, algorithm, prefixes, remaining)?;
            remaining = remaining
                .checked_sub(data.len())
                .ok_or_else(bad_reference)?;
            write(&data);
        }
        for (node, entry) in signature_nodes
            .iter()
            .zip(&entries[signed_references.len()..unsigned_start])
        {
            let id = include_signature_fragment(entry, group, archive, false)?;
            let bytes = archive.canonical_target(id, node, node_algorithm, prefixes)?;
            remaining = remaining
                .checked_sub(bytes.len())
                .ok_or_else(bad_reference)?;
            write(&bytes);
        }
        for (node, context) in properties {
            let bytes = opc_signature_xml::canonicalize_element(
                node,
                context,
                node_algorithm,
                prefixes,
                remaining,
            )?;
            remaining = remaining
                .checked_sub(bytes.len())
                .ok_or_else(bad_reference)?;
            write(&bytes);
        }
        for (node, entry) in objects.iter().zip(&entries[unsigned_end..]) {
            let id = include_signature_fragment(entry, group, archive, false)?;
            let bytes = archive.canonical_target(id, node, node_algorithm, prefixes)?;
            remaining = remaining
                .checked_sub(bytes.len())
                .ok_or_else(bad_reference)?;
            write(&bytes);
        }
        Ok(())
    })?;
    Ok(ArchiveDigest {
        bytes,
        preceding_stamps,
    })
}

fn include_signature_fragment<'data>(
    entry: &'data Element,
    group: &PropertyGroup<'_>,
    archive: &ArchiveReferences<'_>,
    referenced_data: bool,
) -> Result<&'data str, String> {
    if !entry.children.is_empty()
        || !entry.text.trim().is_empty()
        || entry
            .attribute_ns(opc_signature_xml::XML_NAMESPACE, "base")
            .is_some()
        || if referenced_data {
            !matches!(entry.attribute_ns("", "referencedData"), Some("true" | "1"))
        } else {
            !matches!(
                entry.attribute_ns("", "referencedData"),
                None | Some("false" | "0")
            )
        }
    {
        return Err(bad_reference());
    }
    let uri = entry.attribute_ns("", "URI").ok_or_else(bad_reference)?;
    let (path, id) = distributed::bare_pointer(uri)?;
    let signature_document = distributed::PropertyDocument::Package(archive.signature_part());
    if group.document == signature_document {
        if !path.is_empty() {
            return Err(bad_reference());
        }
    } else {
        let declared = group
            .properties
            .attribute_ns("", "Target")
            .and_then(|target| target.split_once('#').map(|(path, _)| path));
        if declared != Some(path) || !group.document.resolves(path, signature_document) {
            return Err(bad_reference());
        }
    }
    Ok(id)
}

fn v122_unsigned_position(name: &str) -> Option<usize> {
    [
        "SignatureTimeStamp",
        "CounterSignature",
        "CompleteCertificateRefs",
        "CompleteRevocationRefs",
        "AttributeCertificateRefs",
        "AttributeRevocationRefs",
        "CertificateValues",
        "RevocationValues",
        "SigAndRefsTimeStamp",
        "RefsOnlyTimeStamp",
        "ArchiveTimeStamp",
    ]
    .iter()
    .position(|entry| *entry == name)
}

/// Reconstruct ETSI TS 101 903 v1.1.1 section 7.7 HashDataInfo in wire order.
fn hash_data_archive(
    root: &Element,
    signed_info: &Element,
    signature_value: &Element,
    group: &PropertyGroup<'_>,
    token: &ArchiveToken<'_>,
    archive: &ArchiveReferences<'_>,
) -> Result<Vec<u8>, String> {
    if group.reference_path.is_some() || group.namespace != XADES_111 {
        return Err("SIGNATURE_UNSUPPORTED_XADES_REFERENCE: detached HashDataInfo archive".into());
    }
    let entries = token
        .property
        .children
        .iter()
        .take_while(|child| child.is(XADES_111, "HashDataInfo"))
        .collect::<Vec<_>>();
    if entries.is_empty()
        || token.property.children[entries.len()..]
            .iter()
            .any(|child| {
                !child.is(XADES_111, "EncapsulatedTimeStamp")
                    && !child.is(XADES_111, "XMLTimeStamp")
            })
    {
        return Err(bad_reference());
    }
    let signed_references = signed_info
        .children
        .iter()
        .filter(|node| node.is(XMLDSIG_NAMESPACE, "Reference"));
    let reference_count = signed_references.clone().count();
    let references = signed_references
        .map(|node| {
            Ok((
                node.attribute_ns("", "URI").ok_or_else(bad_reference)?,
                node,
            ))
        })
        .collect::<Result<BTreeMap<_, _>, String>>()?;
    if references.is_empty() || reference_count > 1024 || entries.len() > 2048 {
        return Err("SIGNATURE_TIMESTAMP_BUDGET: invalid HashDataInfo reference count".into());
    }
    if references.len() != reference_count {
        return Err(bad_reference());
    }
    let mut entries = entries.into_iter();
    let signed = opc_signature::one_child(group.properties, XADES_111, "SignedProperties")?;
    let mut expected = vec![
        signed_info,
        opc_signature::one_child(signed, XADES_111, "SignedSignatureProperties")?,
    ];
    if let Some(properties) =
        opc_signature::optional_child(signed, XADES_111, "SignedDataObjectProperties")?
    {
        expected.push(properties);
    }
    expected.push(signature_value);
    let previous = group
        .signatures
        .children
        .iter()
        .take_while(|node| !std::ptr::eq(*node, token.property))
        .collect::<Vec<_>>();
    for name in [
        "SignatureTimeStamp",
        "CompleteCertificateRefs",
        "CompleteRevocationRefs",
        "CertificateValues",
        "RevocationValues",
        "SigAndRefsTimeStamp",
        "RefsOnlyTimeStamp",
        "ArchiveTimeStamp",
    ] {
        let entries = previous
            .iter()
            .copied()
            .filter(|node| node.is(XADES_111, name));
        let start = expected.len();
        expected.extend(entries);
        if matches!(
            name,
            "CompleteCertificateRefs"
                | "CompleteRevocationRefs"
                | "CertificateValues"
                | "RevocationValues"
        ) && expected.len() != start + 1
        {
            return Err(bad_reference());
        }
    }
    let method =
        opc_signature::one_child(signed_info, XMLDSIG_NAMESPACE, "CanonicalizationMethod")?;
    let c14n = method
        .attribute_ns("", "Algorithm")
        .ok_or_else(bad_reference)?;
    let signed_info_bytes = opc_signature_xml::canonicalize_element(
        signed_info,
        &CanonicalContext::default().descend(root)?,
        c14n,
        &opc_signature::inclusive_prefixes(method)?,
        archive.working_budget(),
    )?;
    let der = token.der.ok_or_else(bad_reference)?;
    opc_signature_timestamp::archive_digest(der, |write| {
        let mut remaining = archive.working_budget();
        let mut unprocessed = references;
        for _ in 0..unprocessed.len() {
            let entry = entries.next().ok_or_else(bad_reference)?;
            let uri = entry.attribute_ns("", "uri").ok_or_else(bad_reference)?;
            let reference = unprocessed.remove(uri).ok_or_else(bad_reference)?;
            let bytes = archive.hash_data_input(entry, uri, Some(reference))?;
            remaining = remaining
                .checked_sub(bytes.len())
                .ok_or_else(bad_reference)?;
            write(&bytes);
        }
        for node in expected {
            let entry = entries.next().ok_or_else(bad_reference)?;
            let id = distributed::element_id(node).ok_or_else(bad_reference)?;
            let uri = format!("#{id}");
            let bytes = archive.hash_data_input(entry, &uri, None)?;
            if std::ptr::eq(node, signed_info) && bytes.as_ref() != signed_info_bytes.as_slice() {
                return Err("SIGNATURE_INVALID_XADES_REFERENCE: HashDataInfo differs from signed SignedInfo".into());
            }
            remaining = remaining
                .checked_sub(bytes.len())
                .ok_or_else(bad_reference)?;
            write(&bytes);
        }
        if entries.next().is_some() {
            return Err(bad_reference());
        }
        Ok(())
    })
}

fn legacy_archive_property(property: &Element) -> bool {
    property.namespace == XADES
        && matches!(
            property.name.as_str(),
            "SignatureTimeStamp"
                | "CounterSignature"
                | "CompleteCertificateRefs"
                | "CompleteRevocationRefs"
                | "AttributeCertificateRefs"
                | "AttributeRevocationRefs"
                | "SigAndRefsTimeStamp"
                | "RefsOnlyTimeStamp"
                | "CertificateValues"
                | "RevocationValues"
                | "AttrAuthoritiesCertValues"
                | "AttributeRevocationValues"
                | "ArchiveTimeStamp"
        )
}
