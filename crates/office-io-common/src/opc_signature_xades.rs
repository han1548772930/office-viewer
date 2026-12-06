//! Office XAdES-T unsigned signature properties from MS-OFFCRYPTO.
//! SignatureTimeStamp binds the canonical ds:SignatureValue element.

use std::collections::BTreeSet;

use crate::conditional_format_xml::Element;
use crate::opc_signature::{self, ArchiveReferences, XMLDSIG_NAMESPACE};
use crate::opc_signature_certificate::{self, CertificateInfo, DigestAlgorithm};
use crate::opc_signature_crl;
use crate::opc_signature_ocsp;
use crate::opc_signature_timestamp;
use crate::opc_signature_xades::distributed::{DistributedProperties, PropertyGroup};
use crate::opc_signature_xades_references::{self, ArchiveToken, ValidationReferences};
use crate::opc_signature_xml::{self, CanonicalContext};
use base64::prelude::{BASE64_STANDARD, Engine};
use serde::Serialize;

#[path = "opc_signature_xades_distributed.rs"]
pub(crate) mod distributed;

pub(crate) const XADES_111: &str = "http://uri.etsi.org/01903/v1.1.1#";
pub(crate) const XADES_122: &str = "http://uri.etsi.org/01903/v1.2.2#";
pub(crate) const XADES_NAMESPACES: &[&str] = &[
    XADES_111,
    XADES_122,
    "http://uri.etsi.org/01903/v1.3.2#",
    "http://uri.etsi.org/01903/v1.4.1#",
];
pub(crate) const XADES: &str = "http://uri.etsi.org/01903/v1.3.2#";
pub(crate) const XADES_141: &str = "http://uri.etsi.org/01903/v1.4.1#";
const PROPERTIES_ID: &str = "idSignedProperties";
const OBJECT_ID: &str = "idXAdESObject";
pub(crate) const PROPERTIES_TYPE: &str = "http://uri.etsi.org/01903#SignedProperties";
pub(crate) const PROPERTIES_REFERENCE: &str = "#idSignedProperties";

fn xades(name: &str) -> Element {
    Element::prefixed(XADES, "xades", name)
}

fn ds(name: &str) -> Element {
    Element::new(XMLDSIG_NAMESPACE, name)
}

fn positive_serial_decimal(serial: &str) -> Result<String, String> {
    let mut digits = vec![0_u32];
    if serial.is_empty() || serial.len() > 42 || !serial.is_ascii() {
        return Err("SIGNATURE_INVALID_CERTIFICATE: invalid XAdES certificate serial".into());
    }
    for character in serial.chars() {
        let mut carry = character
            .to_digit(16)
            .ok_or("SIGNATURE_INVALID_CERTIFICATE: invalid XAdES serial")?;
        for digit in &mut digits {
            carry += *digit * 16;
            *digit = carry % 10;
            carry /= 10;
        }
        while carry != 0 {
            digits.push(carry % 10);
            carry /= 10;
        }
    }
    Ok(digits
        .iter()
        .rev()
        .map(|digit| (b'0' + *digit as u8) as char)
        .collect())
}

pub(crate) fn create_properties(
    certificate: &CertificateInfo,
    signing_time: &str,
    maximum: usize,
) -> Result<(Element, Vec<u8>), String> {
    let mut object = ds("Object");
    object.set_attr("Id", OBJECT_ID);
    let mut qualifying = xades("QualifyingProperties");
    qualifying.set_attr("xmlns:xades", XADES);
    qualifying.set_attr("Target", "#idPackageSignature");
    let mut properties = xades("SignedProperties");
    properties.set_attr("Id", PROPERTIES_ID);
    let mut signed = xades("SignedSignatureProperties");
    let mut time = xades("SigningTime");
    time.set_text(signing_time);
    signed.push(time);
    let mut signing_certificate = xades("SigningCertificate");
    let mut cert = xades("Cert");
    let mut digest = xades("CertDigest");
    let mut method = ds("DigestMethod");
    method.set_attr("Algorithm", opc_signature::SHA256_URI);
    let mut value = ds("DigestValue");
    value.set_text(BASE64_STANDARD.encode(DigestAlgorithm::Sha256.digest(&certificate.der)));
    digest.push(method);
    digest.push(value);
    let mut issuer_serial = xades("IssuerSerial");
    let mut issuer = ds("X509IssuerName");
    issuer.set_text(&certificate.issuer);
    let mut serial = ds("X509SerialNumber");
    serial.set_text(positive_serial_decimal(&certificate.serial_number)?);
    issuer_serial.push(issuer);
    issuer_serial.push(serial);
    cert.push(digest);
    cert.push(issuer_serial);
    signing_certificate.push(cert);
    signed.push(signing_certificate);
    let mut policy = xades("SignaturePolicyIdentifier");
    policy.push(xades("SignaturePolicyImplied"));
    signed.push(policy);
    properties.push(signed);
    let mut root_context = CanonicalContext::default();
    root_context
        .namespaces
        .insert(String::new(), XMLDSIG_NAMESPACE.into());
    let canonical = opc_signature_xml::canonicalize_element(
        &properties,
        &root_context.descend(&object)?.descend(&qualifying)?,
        opc_signature_xml::C14N,
        &BTreeSet::new(),
        maximum,
    )?;
    qualifying.push(properties);
    object.push(qualifying);
    Ok((object, canonical))
}

pub(crate) fn attach_timestamp(root: &mut Element, token: &[u8]) -> Result<(), String> {
    let properties = root
        .children
        .iter_mut()
        .find(|node| {
            node.is(XMLDSIG_NAMESPACE, "Object") && node.attribute_ns("", "Id") == Some(OBJECT_ID)
        })
        .and_then(|object| {
            object
                .children
                .iter_mut()
                .find(|node| node.is(XADES, "QualifyingProperties"))
        })
        .ok_or("SIGNATURE_INVALID_OWNER: prepared XAdES properties are missing")?;
    let mut unsigned = xades("UnsignedProperties");
    let mut unsigned_signature = xades("UnsignedSignatureProperties");
    let mut timestamp = xades("SignatureTimeStamp");
    let mut method = ds("CanonicalizationMethod");
    method.set_attr("Algorithm", opc_signature_xml::C14N);
    timestamp.push(method);
    let mut encapsulated = xades("EncapsulatedTimeStamp");
    encapsulated.set_text(BASE64_STANDARD.encode(token));
    timestamp.push(encapsulated);
    unsigned_signature.push(timestamp);
    unsigned.push(unsigned_signature);
    properties.push(unsigned);
    Ok(())
}

pub(crate) fn canonical_signature_value(root: &Element) -> Result<Vec<u8>, String> {
    let value = opc_signature::one_child(root, XMLDSIG_NAMESPACE, "SignatureValue")?;
    opc_signature_xml::canonicalize_element(
        value,
        &CanonicalContext::default().descend(root)?,
        opc_signature_xml::C14N,
        &BTreeSet::new(),
        128 * 1024,
    )
}

#[derive(Debug)]
#[non_exhaustive]
pub struct EncapsulatedTimestamp {
    pub token: Vec<u8>,
    pub signed_xml: Vec<u8>,
    pub kind: TimestampKind,
    pub property_index: usize,
    pub detached: bool,
    position: (usize, usize),
    preceding_stamps: Vec<(usize, usize)>,
}

impl EncapsulatedTimestamp {
    /// Return indexes in the already ordered timestamp list covered by this token.
    pub fn preceding_validation_indexes(&self, preceding: &[EncapsulatedTimestamp]) -> Vec<usize> {
        preceding
            .iter()
            .enumerate()
            .filter_map(|(index, stamp)| {
                self.preceding_stamps
                    .contains(&stamp.position)
                    .then_some(index)
            })
            .collect()
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub enum TimestampKind {
    Signature,
    SignatureAndReferences,
    References,
    Archive,
}

#[derive(Debug, Default)]
#[non_exhaustive]
pub struct ValidationValues {
    pub certificates: Vec<CertificateInfo>,
    pub revocation_lists: Vec<Vec<u8>>,
    pub ocsp_responses: Vec<Vec<u8>>,
    pub problems: Vec<String>,
}

#[derive(Debug, Default)]
pub(crate) struct XadesEvidence {
    pub timestamps: Vec<EncapsulatedTimestamp>,
    pub validation_timestamps: Vec<EncapsulatedTimestamp>,
    pub validation_timestamp_problems: Vec<String>,
    pub validation_references: ValidationReferences,
    pub values: ValidationValues,
    pub tsa_values: ValidationValues,
    pub timestamp_problems: Vec<String>,
}

fn children<'node>(
    parent: &'node Element,
    namespace: &'static str,
    name: &'static str,
) -> impl Iterator<Item = &'node Element> {
    parent
        .children
        .iter()
        .filter(move |node| node.is(namespace, name))
}

pub(crate) fn is_signed_properties(element: &Element) -> bool {
    XADES_NAMESPACES
        .iter()
        .any(|namespace| element.is(namespace, "SignedProperties"))
}

/// Binding a document signature to one certificate also prevents a different
/// certificate carrying the same public key from replacing the signed identity.
pub(crate) fn signer_indexes(
    root: &Element,
    authenticated_properties: &BTreeSet<*const Element>,
    certificates: &[CertificateInfo],
) -> Result<Option<Vec<usize>>, String> {
    let Some(signature_id) = root.attribute_ns("", "Id") else {
        return Ok(None);
    };
    let target = format!("#{signature_id}");
    let mut indexes: Option<Vec<usize>> = None;
    for object in children(root, XMLDSIG_NAMESPACE, "Object") {
        for &namespace in XADES_NAMESPACES {
            for properties in children(object, namespace, "QualifyingProperties") {
                if properties.attribute_ns("", "Target") != Some(target.as_str()) {
                    continue;
                }
                for signed_properties in children(properties, namespace, "SignedProperties") {
                    if !authenticated_properties.contains(&std::ptr::from_ref(signed_properties)) {
                        continue;
                    }
                    let section = opc_signature::one_child(
                        signed_properties,
                        namespace,
                        "SignedSignatureProperties",
                    )?;
                    let v1 =
                        opc_signature::optional_child(section, namespace, "SigningCertificate")?;
                    let v2 =
                        opc_signature::optional_child(section, namespace, "SigningCertificateV2")?;
                    for signing in [v1, v2].into_iter().flatten() {
                        let certificate = children(signing, namespace, "Cert").next().ok_or(
                            "SIGNATURE_INVALID_CERTIFICATE: XAdES signer certificate is missing",
                        )?;
                        let digest =
                            opc_signature::one_child(certificate, namespace, "CertDigest")?;
                        let method =
                            opc_signature::one_child(digest, XMLDSIG_NAMESPACE, "DigestMethod")?;
                        let algorithm = DigestAlgorithm::from_uri(method.attribute_ns("", "Algorithm")
                            .ok_or("SIGNATURE_INVALID_CERTIFICATE: XAdES signer digest algorithm is missing")?)?;
                        let value =
                            opc_signature::one_child(digest, XMLDSIG_NAMESPACE, "DigestValue")?;
                        let expected = opc_signature::decode_base64(&value.text, 64)?;
                        let matching =
                            |cert: &CertificateInfo| algorithm.digest(&cert.der) == expected;
                        if let Some(existing) = &mut indexes {
                            existing.retain(|&index| matching(&certificates[index]));
                        } else {
                            indexes = Some(
                                certificates
                                    .iter()
                                    .enumerate()
                                    .filter_map(|(index, cert)| matching(cert).then_some(index))
                                    .collect(),
                            );
                        }
                    }
                }
            }
        }
    }
    Ok(indexes)
}

pub(crate) fn read(
    root: &Element,
    signature_value: &Element,
    maximum: usize,
    archive: Option<&ArchiveReferences<'_>>,
) -> XadesEvidence {
    let mut result = XadesEvidence::default();
    if root.attribute_ns("", "Id").is_none_or(str::is_empty) {
        return result;
    }
    let distributed = DistributedProperties::read(root, archive);
    result
        .validation_timestamp_problems
        .extend(distributed.problems.iter().cloned());
    let signature_part = archive.map_or("", ArchiveReferences::signature_part);
    let groups = match distributed.groups(root, signature_part) {
        Ok(groups) => groups,
        Err(error) => {
            result.validation_timestamp_problems.push(error);
            return result;
        }
    };
    let mut available = maximum;
    for (group_index, group) in groups.iter().enumerate() {
        let signatures = group.signatures;
        read_properties(
            root,
            signature_value,
            signatures,
            group.namespace,
            group.reference_path.is_some(),
            &mut available,
            &mut result,
        );
        read_values(
            signatures,
            group.namespace,
            &mut available,
            &mut result.values,
        );
        read_timestamp_values(
            signatures,
            group.namespace,
            &mut available,
            &mut result.tsa_values,
        );
        result
            .validation_references
            .read(signatures, group.namespace);
        read_validation_timestamps(
            root,
            signature_value,
            group_index,
            &groups,
            &mut available,
            &mut result,
            archive,
        );
    }
    order_validation_timestamps(&mut result);
    result.timestamp_problems.sort();
    result.timestamp_problems.dedup();
    for values in [&mut result.values, &mut result.tsa_values] {
        values.problems.sort();
        values.problems.dedup();
    }
    result.validation_timestamp_problems.sort();
    result.validation_timestamp_problems.dedup();
    result
}

fn read_properties(
    root: &Element,
    signature_value: &Element,
    signatures: &Element,
    namespace: &'static str,
    detached: bool,
    available: &mut usize,
    evidence: &mut XadesEvidence,
) {
    for (property_index, stamp) in signatures.children.iter().enumerate() {
        if !stamp.is(namespace, "SignatureTimeStamp") {
            continue;
        }
        if evidence
            .timestamps
            .len()
            .saturating_add(evidence.timestamp_problems.len())
            >= opc_signature_timestamp::TIMESTAMP_COUNT_LIMIT
        {
            break;
        }
        let parsed = timestamp_xml(root, signature_value, stamp, namespace);
        let signed_xml = match parsed {
            Ok(xml) => xml,
            Err(error) => {
                evidence.timestamp_problems.push(error);
                continue;
            }
        };
        let mut tokens = children(stamp, namespace, "EncapsulatedTimeStamp").peekable();
        if tokens.peek().is_none() {
            evidence
                .timestamp_problems
                .push("SIGNATURE_UNSUPPORTED_TIMESTAMP: no embedded DER TimeStampToken".into());
        }
        for node in tokens {
            if evidence
                .timestamps
                .len()
                .saturating_add(evidence.timestamp_problems.len())
                >= opc_signature_timestamp::TIMESTAMP_COUNT_LIMIT
            {
                break;
            }
            let usable = available
                .saturating_sub(signed_xml.len())
                .min(opc_signature_timestamp::TIMESTAMP_BYTE_LIMIT);
            match opc_signature::decode_base64(&node.text, usable) {
                Ok(token) if !token.is_empty() => {
                    *available = available.saturating_sub(token.len() + signed_xml.len());
                    evidence.timestamps.push(EncapsulatedTimestamp {
                        token,
                        signed_xml: signed_xml.clone(),
                        kind: TimestampKind::Signature,
                        property_index,
                        detached,
                        position: (0, property_index),
                        preceding_stamps: Vec::new(),
                    });
                }
                _ => evidence
                    .timestamp_problems
                    .push("SIGNATURE_INVALID_TIMESTAMP: malformed timestamp value".into()),
            }
        }
    }
}

fn read_timestamp_values(
    signatures: &Element,
    namespace: &'static str,
    available: &mut usize,
    result: &mut ValidationValues,
) {
    for (index, node) in signatures.children.iter().enumerate() {
        if timestamp_validation_target(signatures, namespace, index).is_some() {
            read_values(node, XADES, available, result);
            if namespace != XADES {
                read_values(node, namespace, available, result);
            }
        }
    }
}

pub(crate) fn timestamp_validation_target(
    signatures: &Element,
    namespace: &str,
    index: usize,
) -> Option<usize> {
    let values = signatures.children.get(index)?;
    if !values.is(XADES_141, "TimeStampValidationData") {
        return None;
    }
    let is_stamp = |node: &Element| {
        [
            "SignatureTimeStamp",
            "RefsOnlyTimeStamp",
            "SigAndRefsTimeStamp",
        ]
        .iter()
        .any(|name| node.is(namespace, name))
            || node.is(XADES, "ArchiveTimeStamp")
            || node.is(XADES_141, "ArchiveTimeStamp")
            || node.is(XADES_141, "ArchiveTimeStampV2")
    };
    if let Some(uri) = values.attribute_ns("", "URI") {
        let id = uri.strip_prefix('#').filter(|id| !id.is_empty())?;
        signatures
            .children
            .iter()
            .position(|target| is_stamp(target) && target.attribute_ns("", "Id") == Some(id))
    } else {
        index
            .checked_sub(1)
            .filter(|&previous| signatures.children.get(previous).is_some_and(is_stamp))
    }
}

fn read_values(
    container: &Element,
    namespace: &'static str,
    available: &mut usize,
    evidence: &mut ValidationValues,
) {
    for values in children(container, namespace, "RevocationValues") {
        for lists in children(values, namespace, "CRLValues") {
            for node in children(lists, namespace, "EncapsulatedCRLValue") {
                if evidence
                    .revocation_lists
                    .len()
                    .saturating_add(evidence.problems.len())
                    >= opc_signature_crl::CRL_COUNT_LIMIT
                {
                    break;
                }
                let usable = (*available).min(opc_signature_crl::CRL_BYTE_LIMIT);
                match opc_signature::decode_base64(&node.text, usable) {
                    Ok(list) if !list.is_empty() => {
                        *available -= list.len();
                        evidence.revocation_lists.push(list);
                    }
                    _ => evidence
                        .problems
                        .push("SIGNATURE_INVALID_CRL: malformed XAdES CRL value".into()),
                }
            }
        }
        for responses in children(values, namespace, "OCSPValues") {
            for node in children(responses, namespace, "EncapsulatedOCSPValue") {
                if evidence.ocsp_responses.len() >= opc_signature_ocsp::RESPONSE_COUNT_LIMIT {
                    break;
                }
                let usable = (*available).min(opc_signature_ocsp::RESPONSE_BYTE_LIMIT);
                match opc_signature::decode_base64(&node.text, usable) {
                    Ok(response) if !response.is_empty() => {
                        *available -= response.len();
                        evidence.ocsp_responses.push(response);
                    }
                    _ => evidence
                        .problems
                        .push("SIGNATURE_INVALID_OCSP: malformed XAdES OCSP value".into()),
                }
            }
        }
    }
    for values in children(container, namespace, "CertificateValues") {
        for node in children(values, namespace, "EncapsulatedX509Certificate") {
            if evidence.certificates.len() >= 32 {
                return;
            }
            let usable = (*available).min(opc_signature_certificate::CERTIFICATE_BYTE_LIMIT);
            let certificate = opc_signature::decode_base64(&node.text, usable)
                .and_then(|der| opc_signature_certificate::parse_certificate(&der));
            match certificate {
                Ok(certificate) => {
                    *available = available.saturating_sub(certificate.der.len());
                    evidence.certificates.push(certificate);
                }
                Err(_) => evidence.problems.push(
                    "SIGNATURE_INVALID_CERTIFICATE: malformed XAdES certificate value".into(),
                ),
            }
        }
    }
}

fn read_validation_timestamps(
    root: &Element,
    signature_value: &Element,
    group_index: usize,
    groups: &[PropertyGroup<'_>],
    available: &mut usize,
    evidence: &mut XadesEvidence,
    archive: Option<&ArchiveReferences<'_>>,
) {
    let group = &groups[group_index];
    let namespace = group.namespace;
    let signatures = group.signatures;
    let context = &group.context;
    for (property_index, stamp) in signatures.children.iter().enumerate() {
        let kind = if stamp.is(namespace, "SigAndRefsTimeStamp") {
            TimestampKind::SignatureAndReferences
        } else if stamp.is(namespace, "RefsOnlyTimeStamp") {
            TimestampKind::References
        } else if XADES_NAMESPACES
            .iter()
            .any(|namespace| stamp.is(namespace, "ArchiveTimeStamp"))
            || stamp.is(XADES_141, "ArchiveTimeStamp")
            || stamp.is(XADES_141, "ArchiveTimeStampV2")
        {
            TimestampKind::Archive
        } else {
            continue;
        };
        if evidence
            .validation_timestamps
            .len()
            .saturating_add(evidence.validation_timestamp_problems.len())
            >= opc_signature_timestamp::TIMESTAMP_COUNT_LIMIT
        {
            break;
        }
        let xml = if kind == TimestampKind::Archive {
            Vec::new()
        } else {
            match opc_signature_xades_references::timestamp_xml(
                root,
                signature_value,
                signatures,
                context,
                stamp,
                namespace,
                kind == TimestampKind::SignatureAndReferences,
            ) {
                Ok(xml) => xml,
                Err(error) => {
                    evidence.validation_timestamp_problems.push(error);
                    continue;
                }
            }
        };
        let mut tokens = stamp
            .children
            .iter()
            .filter(|node| {
                node.is(namespace, "EncapsulatedTimeStamp")
                    || kind == TimestampKind::Archive && node.is(XADES, "EncapsulatedTimeStamp")
            })
            .peekable();
        if tokens.peek().is_none() {
            evidence.validation_timestamp_problems.push(
                "SIGNATURE_UNSUPPORTED_XADES_REFERENCE: timestamp lacks an embedded DER value"
                    .into(),
            );
        }
        for node in tokens {
            if evidence
                .validation_timestamps
                .len()
                .saturating_add(evidence.validation_timestamp_problems.len())
                >= opc_signature_timestamp::TIMESTAMP_COUNT_LIMIT
            {
                break;
            }
            let usable = available
                .saturating_sub(xml.len())
                .min(opc_signature_timestamp::TIMESTAMP_BYTE_LIMIT);
            match opc_signature::decode_base64(&node.text, usable) {
                Ok(token) if !token.is_empty() => {
                    let measured = if kind == TimestampKind::Archive {
                        archive.ok_or("SIGNATURE_UNSUPPORTED_XADES_REFERENCE: archive references unavailable".into())
                            .and_then(|archive| {
                                opc_signature_xades_references::archive_digest(
                                    root,
                                    signature_value,
                                    group,
                                    groups,
                                    Some(ArchiveToken { property: stamp, der: Some(&token) }),
                                    archive,
                                )
                            })
                    } else {
                        Ok(opc_signature_xades_references::ArchiveDigest {
                            bytes: xml.clone(),
                            preceding_stamps: Vec::new(),
                        })
                    };
                    let (signed_xml, preceding_stamps) = match measured {
                        Ok(result)
                            if result.bytes.len().saturating_add(token.len()) <= *available =>
                        {
                            (result.bytes, result.preceding_stamps)
                        }
                        Ok(_) => {
                            evidence.validation_timestamp_problems.push(
                                "SIGNATURE_TIMESTAMP_BUDGET: archive digest exceeds budget".into(),
                            );
                            continue;
                        }
                        Err(error) => {
                            evidence.validation_timestamp_problems.push(error);
                            continue;
                        }
                    };
                    *available -= token.len() + signed_xml.len();
                    evidence.validation_timestamps.push(EncapsulatedTimestamp {
                        token,
                        signed_xml,
                        kind,
                        property_index,
                        detached: group.reference_path.is_some(),
                        position: (group_index, property_index),
                        preceding_stamps,
                    });
                }
                _ => evidence
                    .validation_timestamp_problems
                    .push("SIGNATURE_INVALID_XADES_REFERENCE: invalid timestamp value".into()),
            }
        }
    }
}

fn order_validation_timestamps(evidence: &mut XadesEvidence) {
    let mut pending = std::mem::take(&mut evidence.validation_timestamps);
    while !pending.is_empty() {
        let next = pending.iter().position(|stamp| {
            !pending
                .iter()
                .any(|other| stamp.preceding_stamps.contains(&other.position))
        });
        let Some(index) = next else {
            evidence.validation_timestamp_problems.push(
                "SIGNATURE_INVALID_XADES_REFERENCE: archive timestamp dependency cycle".into(),
            );
            break;
        };
        evidence.validation_timestamps.push(pending.remove(index));
    }
}

fn timestamp_xml(
    root: &Element,
    signature_value: &Element,
    stamp: &Element,
    namespace: &'static str,
) -> Result<Vec<u8>, String> {
    let mut transform =
        opc_signature::optional_child(stamp, XMLDSIG_NAMESPACE, "CanonicalizationMethod")?;
    let mut legacy_transform = false;
    let include = opc_signature::optional_child(stamp, namespace, "Include")?;
    let hash_data = opc_signature::optional_child(stamp, namespace, "HashDataInfo")?;
    if include.is_some() && hash_data.is_some() {
        return Err("SIGNATURE_INVALID_TIMESTAMP: conflicting timestamp references".into());
    }
    if let Some(reference) = include.or(hash_data) {
        let attr = if include.is_some() { "URI" } else { "uri" };
        let value_id = signature_value.attribute_ns("", "Id");
        let target = reference
            .attribute_ns("", attr)
            .and_then(|uri| uri.strip_prefix('#'));
        if target.is_none_or(str::is_empty)
            || value_id != target
            || !matches!(
                reference.attribute_ns("", "referencedData"),
                None | Some("false" | "0")
            )
        {
            return Err(
                "SIGNATURE_INVALID_TIMESTAMP: reference must target this SignatureValue".into(),
            );
        }
        if let Some(transforms) =
            opc_signature::optional_child(reference, XMLDSIG_NAMESPACE, "Transforms")?
        {
            if include.is_some() || transform.is_some() || transforms.children.len() != 1 {
                return Err(
                    "SIGNATURE_UNSUPPORTED_TIMESTAMP: timestamp reference transforms".into(),
                );
            }
            transform = Some(opc_signature::one_child(
                transforms,
                XMLDSIG_NAMESPACE,
                "Transform",
            )?);
            legacy_transform = true;
        }
    }
    let mut inclusions = BTreeSet::new();
    let algorithm = if let Some(method) = transform {
        inclusions = opc_signature::inclusive_prefixes(method)?;
        let algorithm = method
            .attribute_ns("", "Algorithm")
            .ok_or("SIGNATURE_INVALID_TIMESTAMP: canonicalization algorithm missing")?;
        if legacy_transform
            && algorithm == "http://www.w3.org/2000/09/xmldsig#base64"
            && inclusions.is_empty()
        {
            return opc_signature::decode_base64(&signature_value.text, 16 * 1024);
        }
        algorithm
    } else {
        opc_signature_xml::C14N
    };
    opc_signature_xml::canonicalize_element(
        signature_value,
        &CanonicalContext::default().descend(root)?,
        algorithm,
        &inclusions,
        128 * 1024,
    )
}

#[cfg(test)]
mod tests {
    use base64::prelude::{BASE64_STANDARD, Engine};

    use crate::conditional_format_xml;
    use crate::opc_signature;
    use crate::opc_signature::XMLDSIG_NAMESPACE;
    use crate::opc_signature_certificate::DigestAlgorithm;
    use crate::opc_signature_certificate::parse_certificate;
    use crate::opc_signature_xades_references::ValidationReferenceStatus;

    #[test]
    fn xades_retains_offline_certificates_and_ocsp_evidence_for_the_target_signature() {
        let certificate =
            BASE64_STANDARD.encode(include_bytes!("fixtures/office-signatures/tsa.der"));
        let response = include_bytes!("fixtures/office-signatures/good.ocsp");
        let ocsp = BASE64_STANDARD.encode(response);
        let xml = format!(
            r##"<Signature xmlns="{XMLDSIG_NAMESPACE}" Id="signed">
<SignatureValue>YWJj</SignatureValue>
<Object><QualifyingProperties xmlns="{}" Target="#signed"><UnsignedProperties><UnsignedSignatureProperties>
<CertificateValues><EncapsulatedX509Certificate>{certificate}</EncapsulatedX509Certificate></CertificateValues>
<RevocationValues><OCSPValues><EncapsulatedOCSPValue>{ocsp}</EncapsulatedOCSPValue></OCSPValues></RevocationValues>
</UnsignedSignatureProperties></UnsignedProperties></QualifyingProperties></Object>
</Signature>"##,
            super::XADES,
        );
        let root = conditional_format_xml::parse(&xml).expect("fixture XML");
        let signature = opc_signature::one_child(&root, XMLDSIG_NAMESPACE, "SignatureValue")
            .expect("fixture signature value");
        let evidence = super::read(&root, signature, 1_000_000, None);
        assert_eq!(evidence.values.certificates.len(), 1);
        assert_eq!(evidence.values.ocsp_responses.len(), 1);
        assert_eq!(
            evidence.values.ocsp_responses[0].as_slice(),
            response.as_slice()
        );
        assert!(
            evidence.values.problems.is_empty(),
            "valid embedded DER should not produce a diagnostic"
        );

        let wrong_target = conditional_format_xml::parse(&xml.replace("#signed", "#unrelated"))
            .expect("different signature target XML");
        let evidence = super::read(&wrong_target, signature, 1_000_000, None);
        assert!(
            evidence.values.certificates.is_empty() && evidence.values.ocsp_responses.is_empty(),
            "unsigned evidence for another signature must not be attached"
        );
    }

    #[test]
    fn xades_reference_timestamps_cover_the_prescribed_sequence_and_exact_values() {
        let certificate = include_bytes!("fixtures/office-signatures/tsa.der");
        let ocsp = include_bytes!("fixtures/office-signatures/good.ocsp");
        let certificate_digest =
            BASE64_STANDARD.encode(DigestAlgorithm::Sha256.digest(certificate));
        let ocsp_digest = BASE64_STANDARD.encode(DigestAlgorithm::Sha256.digest(ocsp));
        let xml = format!(
            r##"<Signature xmlns="{XMLDSIG_NAMESPACE}" Id="signed">
<SignatureValue Id="value">YWJj</SignatureValue>
<Object><x:QualifyingProperties xmlns:x="{}" Target="#signed"><x:UnsignedProperties><x:UnsignedSignatureProperties>
<x:SignatureTimeStamp Id="prior"><x:EncapsulatedTimeStamp>Aw==</x:EncapsulatedTimeStamp></x:SignatureTimeStamp>
<x:CompleteCertificateRefs Id="certs"><x:CertRefs><x:Cert><x:CertDigest>
<DigestMethod Algorithm="{}"/><DigestValue>{certificate_digest}</DigestValue>
</x:CertDigest></x:Cert></x:CertRefs></x:CompleteCertificateRefs>
<x:CompleteRevocationRefs Id="revocation"><x:OCSPRefs><x:OCSPRef><x:DigestAlgAndValue>
<DigestMethod Algorithm="{}"/><DigestValue>{ocsp_digest}</DigestValue>
</x:DigestAlgAndValue></x:OCSPRef></x:OCSPRefs></x:CompleteRevocationRefs>
<x:SigAndRefsTimeStamp><x:EncapsulatedTimeStamp>AQ==</x:EncapsulatedTimeStamp></x:SigAndRefsTimeStamp>
<x:RefsOnlyTimeStamp><x:Include URI="#certs"/><x:Include URI="#revocation"/><x:EncapsulatedTimeStamp>Ag==</x:EncapsulatedTimeStamp></x:RefsOnlyTimeStamp>
</x:UnsignedSignatureProperties></x:UnsignedProperties></x:QualifyingProperties></Object>
</Signature>"##,
            super::XADES,
            opc_signature::SHA256_URI,
            opc_signature::SHA256_URI,
        );
        let root = conditional_format_xml::parse(&xml).expect("timestamp fixture XML");
        let value = opc_signature::one_child(&root, XMLDSIG_NAMESPACE, "SignatureValue")
            .expect("actual value");
        let evidence = super::read(&root, value, 1_000_000, None);
        assert_eq!(evidence.timestamps.len(), 1);
        assert_eq!(evidence.validation_timestamps.len(), 2);
        assert!(
            evidence.validation_timestamp_problems.is_empty(),
            "both timestamp shapes are supported"
        );
        let covered = std::str::from_utf8(&evidence.validation_timestamps[0].signed_xml)
            .expect("canonical XML");
        let offsets = [
            "<SignatureValue ",
            "<x:SignatureTimeStamp ",
            "<x:CompleteCertificateRefs ",
            "<x:CompleteRevocationRefs ",
        ]
        .map(|name| covered.find(name).expect("covered element exists"));
        assert!(
            offsets.windows(2).all(|pair| pair[0] < pair[1]),
            "combined timestamp preserves the prescribed order"
        );
        let covered = std::str::from_utf8(&evidence.validation_timestamps[1].signed_xml)
            .expect("canonical XML");
        assert!(
            !covered.contains("SignatureValue") && !covered.contains("SignatureTimeStamp"),
            "refs-only timestamp covers the two reference elements"
        );
        let cert = parse_certificate(certificate).expect("public certificate fixture");
        assert_eq!(
            evidence.validation_references.status(
                std::slice::from_ref(&cert),
                &[],
                &[ocsp.to_vec()]
            ),
            Some(ValidationReferenceStatus::Matched)
        );
        assert_eq!(
            evidence
                .validation_references
                .status(&[cert], &[], &[vec![0]]),
            Some(ValidationReferenceStatus::Unresolved),
            "changed OCSP bytes cannot resolve a signed reference"
        );

        let wrong = xml.replace("URI=\"#revocation\"", "URI=\"#value\"");
        let root = conditional_format_xml::parse(&wrong).expect("alternate reference fixture");
        let value = opc_signature::one_child(&root, XMLDSIG_NAMESPACE, "SignatureValue")
            .expect("actual value");
        let evidence = super::read(&root, value, 1_000_000, None);
        assert_eq!(
            evidence.validation_timestamps.len(),
            1,
            "a refs-only timestamp cannot cover a different node"
        );
    }
}
