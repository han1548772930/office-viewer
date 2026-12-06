//! Office XAdES-T unsigned signature properties from MS-OFFCRYPTO.
//! SignatureTimeStamp binds the canonical ds:SignatureValue element.

use std::collections::BTreeSet;

use crate::conditional_format_xml::Element;
use crate::opc_signature::{self, XMLDSIG_NAMESPACE};
use crate::opc_signature_certificate::{self, CertificateInfo, DigestAlgorithm};
use crate::opc_signature_crl;
use crate::opc_signature_ocsp;
use crate::opc_signature_timestamp;
use crate::opc_signature_xml::{self, CanonicalContext};
use base64::prelude::{BASE64_STANDARD, Engine};

const XADES_NAMESPACES: &[&str] = &[
    "http://uri.etsi.org/01903/v1.1.1#",
    "http://uri.etsi.org/01903/v1.2.2#",
    "http://uri.etsi.org/01903/v1.3.2#",
    "http://uri.etsi.org/01903/v1.4.1#",
];
const XADES: &str = "http://uri.etsi.org/01903/v1.3.2#";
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
}

#[derive(Debug, Default)]
pub(crate) struct XadesEvidence {
    pub timestamps: Vec<EncapsulatedTimestamp>,
    pub certificates: Vec<CertificateInfo>,
    pub revocation_lists: Vec<Vec<u8>>,
    pub ocsp_responses: Vec<Vec<u8>>,
    pub timestamp_problems: Vec<String>,
    pub revocation_problems: Vec<String>,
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

pub(crate) fn read(root: &Element, signature_value: &Element, maximum: usize) -> XadesEvidence {
    let mut result = XadesEvidence::default();
    let Some(id) = root.attribute_ns("", "Id").filter(|id| !id.is_empty()) else {
        return result;
    };
    let target = format!("#{id}");
    let mut available = maximum;
    for object in children(root, XMLDSIG_NAMESPACE, "Object") {
        for &namespace in XADES_NAMESPACES {
            for properties in children(object, namespace, "QualifyingProperties") {
                if properties.attribute_ns("", "Target") != Some(target.as_str()) {
                    continue;
                }
                for unsigned in children(properties, namespace, "UnsignedProperties") {
                    for signatures in children(unsigned, namespace, "UnsignedSignatureProperties") {
                        read_properties(
                            root,
                            signature_value,
                            signatures,
                            namespace,
                            &mut available,
                            &mut result,
                        );
                    }
                }
            }
        }
    }
    result.timestamp_problems.sort();
    result.timestamp_problems.dedup();
    result.revocation_problems.sort();
    result.revocation_problems.dedup();
    result
}

fn read_properties(
    root: &Element,
    signature_value: &Element,
    signatures: &Element,
    namespace: &'static str,
    available: &mut usize,
    evidence: &mut XadesEvidence,
) {
    for stamp in children(signatures, namespace, "SignatureTimeStamp") {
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
                    });
                }
                _ => evidence
                    .timestamp_problems
                    .push("SIGNATURE_INVALID_TIMESTAMP: malformed timestamp value".into()),
            }
        }
    }
    for values in children(signatures, namespace, "RevocationValues") {
        for lists in children(values, namespace, "CRLValues") {
            for node in children(lists, namespace, "EncapsulatedCRLValue") {
                if evidence
                    .revocation_lists
                    .len()
                    .saturating_add(evidence.revocation_problems.len())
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
                        .revocation_problems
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
                    _ => evidence.revocation_problems.push("SIGNATURE_INVALID_OCSP: malformed XAdES OCSP value".into()),
                }
            }
        }
    }
    for values in children(signatures, namespace, "CertificateValues") {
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
                Err(_) => evidence.revocation_problems.push("SIGNATURE_INVALID_CERTIFICATE: malformed XAdES certificate value".into()),
            }
        }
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
