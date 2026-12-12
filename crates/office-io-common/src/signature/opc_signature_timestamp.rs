//! RFC 3161 TimeStampToken and RFC 5652 CMS signed-attribute verification.
//! Public key verification uses the same browser-backed path as Office signatures.

use std::collections::BTreeSet;

use der::asn1::{AnyRef, GeneralizedTime, ObjectIdentifier, OctetStringRef, UintRef};
use der::{Decode, Encode, Reader, Sequence, SliceReader, Tag, TagNumber, Tagged};
use pkcs8::AlgorithmIdentifierRef;
use x509_cert::Certificate;
use x509_cert::ext::pkix::SubjectAltName;
use x509_cert::ext::pkix::name::GeneralName;
use x509_cert::name::Name;

use crate::opc_signature_certificate;
use crate::opc_signature_certificate::{
    CertificateInfo, CertificateSignatureAlgorithm, DigestAlgorithm,
};
use crate::opc_signature_ocsp;

pub const TIMESTAMP_BYTE_LIMIT: usize = 512 * 1024;
pub const TIMESTAMP_COUNT_LIMIT: usize = 8;
pub const TIMESTAMP_RESPONSE_LIMIT: usize = TIMESTAMP_BYTE_LIMIT + 8 * 1024;
pub const TIMESTAMP_NONCE_BYTES: usize = 16;
pub const TIMESTAMP_INPUT_LIMIT: usize = 1024 * 1024;
const CMS_SIGNED_DATA: ObjectIdentifier = ObjectIdentifier::new_unwrap("1.2.840.113549.1.7.2");
const CMS_DATA: ObjectIdentifier = ObjectIdentifier::new_unwrap("1.2.840.113549.1.7.1");
const TST_INFO: ObjectIdentifier = ObjectIdentifier::new_unwrap("1.2.840.113549.1.9.16.1.4");
const CONTENT_TYPE: ObjectIdentifier = ObjectIdentifier::new_unwrap("1.2.840.113549.1.9.3");
const MESSAGE_DIGEST: ObjectIdentifier = ObjectIdentifier::new_unwrap("1.2.840.113549.1.9.4");
const ESS_V1: ObjectIdentifier = ObjectIdentifier::new_unwrap("1.2.840.113549.1.9.16.2.12");
const ESS_V2: ObjectIdentifier = ObjectIdentifier::new_unwrap("1.2.840.113549.1.9.16.2.47");
const SHA256: ObjectIdentifier = ObjectIdentifier::new_unwrap("2.16.840.1.101.3.4.2.1");
const CMS_OCSP: ObjectIdentifier = ObjectIdentifier::new_unwrap("1.3.6.1.5.5.7.16.2");

#[non_exhaustive]
pub struct TimestampMaterial {
    pub generated_at_ms: u64,
    pub signed_attributes: Vec<u8>,
    pub signature: Vec<u8>,
    pub algorithm: CertificateSignatureAlgorithm,
    pub certificates: Vec<CertificateInfo>,
    pub embedded_certificate_count: usize,
    pub signer_index: usize,
    pub revocation_lists: Vec<Vec<u8>>,
    pub ocsp_responses: Vec<Vec<u8>>,
    nonce: Option<Vec<u8>>,
    imprint_algorithm: DigestAlgorithm,
}

#[derive(Sequence)]
struct MessageImprint<'a> {
    algorithm: AlgorithmIdentifierRef<'a>,
    message: OctetStringRef<'a>,
}

#[derive(Sequence)]
struct TimestampRequest<'a> {
    version: u32,
    imprint: MessageImprint<'a>,
    nonce: UintRef<'a>,
    certificate_requested: bool,
}

/// Encode a request over the canonical SignatureValue, asking the TSA to embed
/// its signer certificate. The signature and document are never sent to the TSA.
pub fn request(signed_xml: &[u8], nonce: &[u8; TIMESTAMP_NONCE_BYTES]) -> Result<Vec<u8>, String> {
    if signed_xml.is_empty() || signed_xml.len() > 128 * 1024 {
        return Err(invalid());
    }
    let imprint = DigestAlgorithm::Sha256.digest(signed_xml);
    request_for_imprint(&imprint, nonce)
}

pub(crate) fn request_for_imprint(
    imprint: &[u8],
    nonce: &[u8; TIMESTAMP_NONCE_BYTES],
) -> Result<Vec<u8>, String> {
    if imprint.len() != DigestAlgorithm::Sha256.byte_length() || nonce.iter().all(|&byte| byte == 0)
    {
        return Err(invalid());
    }
    TimestampRequest {
        version: 1,
        imprint: MessageImprint {
            algorithm: AlgorithmIdentifierRef {
                oid: SHA256,
                parameters: None,
            },
            message: OctetStringRef::new(imprint).map_err(|_| invalid())?,
        },
        nonce: UintRef::new(nonce).map_err(|_| invalid())?,
        certificate_requested: true,
    }
    .to_der()
    .map_err(|_| invalid())
}

/// Extract a successful TimeStampResp token and enforce request binding before
/// it enters the OPC package. The Worker subsequently validates its signature
/// and trusted issuer chain on the completed package.
pub fn checked_response<'data>(
    response: &'data [u8],
    signed_xml: &[u8],
    nonce: &[u8; TIMESTAMP_NONCE_BYTES],
    working_budget: usize,
) -> Result<&'data [u8], String> {
    if signed_xml.is_empty() || signed_xml.len() > TIMESTAMP_INPUT_LIMIT {
        return Err(
            "SIGNATURE_TIMESTAMP_BUDGET: timestamp input exceeds its working budget".into(),
        );
    }
    checked_response_for_imprint(
        response,
        &DigestAlgorithm::Sha256.digest(signed_xml),
        nonce,
        working_budget,
    )
}

pub(crate) fn checked_response_for_imprint<'data>(
    response: &'data [u8],
    imprint: &[u8],
    nonce: &[u8; TIMESTAMP_NONCE_BYTES],
    working_budget: usize,
) -> Result<&'data [u8], String> {
    if response.is_empty() || response.len() > TIMESTAMP_RESPONSE_LIMIT {
        return Err("SIGNATURE_TIMESTAMP_BUDGET: invalid timestamp response size".into());
    }
    let mut packet = reader(
        AnyRef::from_der(response).map_err(|_| invalid())?,
        Tag::Sequence,
    )?;
    let mut status = reader(decode(&mut packet)?, Tag::Sequence)?;
    if decode::<u32>(&mut status)? > 1 {
        return Err(
            "SIGNATURE_TIMESTAMP_REJECTED: timestamp authority rejected the request".into(),
        );
    }
    optional(&mut status, Tag::Sequence)?;
    status.finish(()).map_err(|_| invalid())?;
    let token = packet.tlv_bytes().map_err(|_| invalid())?;
    packet.finish(()).map_err(|_| invalid())?;
    let expected = UintRef::new(nonce).map_err(|_| invalid())?;
    let material = inspect_with_certificates(
        token,
        TimestampInput::Imprint(imprint),
        Vec::new(),
        working_budget,
    )?;
    if material.nonce.as_deref() != Some(expected.as_bytes()) {
        return Err(
            "SIGNATURE_TIMESTAMP_NONCE: timestamp response does not match this request".into(),
        );
    }
    if material.imprint_algorithm != DigestAlgorithm::Sha256 {
        return Err(
            "SIGNATURE_INVALID_TIMESTAMP: timestamp response changed the request algorithm".into(),
        );
    }
    Ok(token)
}

fn invalid() -> String {
    "SIGNATURE_INVALID_TIMESTAMP: invalid RFC 3161 timestamp or message imprint".into()
}

fn unsupported(feature: &str) -> String {
    format!("SIGNATURE_UNSUPPORTED_TIMESTAMP: {feature}")
}

fn context(number: TagNumber, constructed: bool) -> Tag {
    Tag::ContextSpecific {
        constructed,
        number,
    }
}

fn reader(value: AnyRef<'_>, expected: Tag) -> Result<SliceReader<'_>, String> {
    if value.tag() != expected {
        return Err(invalid());
    }
    SliceReader::new(value.value()).map_err(|_| invalid())
}

fn decode<'data, T: Decode<'data>>(input: &mut SliceReader<'data>) -> Result<T, String> {
    input.decode().map_err(|_| invalid())
}

fn optional<'data>(
    input: &mut SliceReader<'data>,
    tag: Tag,
) -> Result<Option<AnyRef<'data>>, String> {
    if input.is_finished() || input.peek_tag().map_err(|_| invalid())? != tag {
        return Ok(None);
    }
    decode(input).map(Some)
}

fn one<'data, T: Decode<'data>>(value: AnyRef<'data>, tag: Tag) -> Result<T, String> {
    let mut input = reader(value, tag)?;
    let result = decode(&mut input)?;
    input.finish(result).map_err(|_| invalid())
}

fn digest(
    algorithm: AlgorithmIdentifierRef<'_>,
) -> Result<(DigestAlgorithm, &'static str), String> {
    if algorithm
        .parameters
        .is_some_and(|parameter| !parameter.is_null())
    {
        return Err(invalid());
    }
    match algorithm.oid.to_string().as_str() {
        "1.3.14.3.2.26" => Ok((DigestAlgorithm::Sha1, "SHA-1")),
        "2.16.840.1.101.3.4.2.4" => Ok((DigestAlgorithm::Sha224, "SHA-224")),
        "2.16.840.1.101.3.4.2.1" => Ok((DigestAlgorithm::Sha256, "SHA-256")),
        "2.16.840.1.101.3.4.2.2" => Ok((DigestAlgorithm::Sha384, "SHA-384")),
        "2.16.840.1.101.3.4.2.3" => Ok((DigestAlgorithm::Sha512, "SHA-512")),
        _ => Err(unsupported("CMS digest algorithm")),
    }
}

fn time_ms(seconds: AnyRef<'_>) -> Result<u64, String> {
    if seconds.tag() != Tag::GeneralizedTime {
        return Err(invalid());
    }
    let text = seconds.value().strip_suffix(b"Z").ok_or_else(invalid)?;
    let mut whole_seconds = [b'Z'; 15];
    whole_seconds[..14].copy_from_slice(text.get(..14).ok_or_else(invalid)?);
    let time: GeneralizedTime = AnyRef::new(Tag::GeneralizedTime, &whole_seconds)
        .and_then(AnyRef::decode_as)
        .map_err(|_| invalid())?;
    let mut fraction = 0;
    if text.len() > 14 {
        let digits = text[14..].strip_prefix(b".").ok_or_else(invalid)?;
        if digits.is_empty()
            || digits.len() > 9
            || digits.last() == Some(&b'0')
            || !digits.iter().all(u8::is_ascii_digit)
        {
            return Err(invalid());
        }
        for (index, factor) in [100, 10, 1].into_iter().enumerate() {
            if let Some(digit) = digits.get(index) {
                fraction += u64::from(digit - b'0') * factor;
            }
        }
    }
    Ok(time.to_unix_duration().as_secs() * 1000 + fraction)
}

struct TimestampInfo<'data> {
    generated_at_ms: u64,
    authority: Option<GeneralName>,
    nonce: Option<&'data [u8]>,
    imprint_algorithm: DigestAlgorithm,
}

fn tst_info<'data>(
    content: &'data [u8],
    valid_imprint: impl FnOnce(DigestAlgorithm, &[u8]) -> bool,
) -> Result<TimestampInfo<'data>, String> {
    let mut input = reader(
        AnyRef::from_der(content).map_err(|_| invalid())?,
        Tag::Sequence,
    )?;
    let (algorithm, declared) = message_imprint(&mut input)?;
    if !valid_imprint(algorithm, declared) {
        return Err(invalid());
    }
    let serial: UintRef<'_> = decode(&mut input)?;
    if serial.as_bytes().len() > 20 {
        return Err(invalid());
    }
    let time = time_ms(decode(&mut input)?)?;
    if let Some(accuracy) = optional(&mut input, Tag::Sequence)? {
        let mut fields = reader(accuracy, Tag::Sequence)?;
        if let Some(seconds) = optional(&mut fields, Tag::Integer)? {
            let _: u32 = seconds.decode_as().map_err(|_| invalid())?;
        }
        for number in [TagNumber::N0, TagNumber::N1] {
            if let Some(subsecond) = optional(&mut fields, context(number, false))? {
                let value: u32 = AnyRef::new(Tag::Integer, subsecond.value())
                    .and_then(AnyRef::decode_as)
                    .map_err(|_| invalid())?;
                if !(1..=999).contains(&value) {
                    return Err(invalid());
                }
            }
        }
        fields.finish(()).map_err(|_| invalid())?;
    }
    optional(&mut input, Tag::Boolean)?
        .map(|value| value.decode_as::<bool>())
        .transpose()
        .map_err(|_| invalid())?;
    let nonce = optional(&mut input, Tag::Integer)?
        .map(|value| {
            value
                .decode_as::<UintRef<'_>>()
                .map(|integer| integer.as_bytes())
        })
        .transpose()
        .map_err(|_| invalid())?;
    if nonce.is_some_and(|bytes| bytes.len() > 32) {
        return Err(invalid());
    }
    let authority = optional(&mut input, context(TagNumber::N0, true))?
        .map(|value| one(value, context(TagNumber::N0, true)))
        .transpose()?;
    if optional(&mut input, context(TagNumber::N1, true))?.is_some() {
        return Err(unsupported("TSTInfo extensions"));
    }
    input.finish(()).map_err(|_| invalid())?;
    Ok(TimestampInfo {
        generated_at_ms: time,
        authority,
        nonce,
        imprint_algorithm: algorithm,
    })
}

fn message_imprint<'data>(
    input: &mut SliceReader<'data>,
) -> Result<(DigestAlgorithm, &'data [u8]), String> {
    if decode::<u32>(input)? != 1 {
        return Err(unsupported("TSTInfo version"));
    }
    let _: ObjectIdentifier = decode(input)?;
    let mut imprint = reader(decode(input)?, Tag::Sequence)?;
    let (algorithm, _) = digest(decode(&mut imprint)?)?;
    let value: OctetStringRef<'_> = decode(&mut imprint)?;
    if value.as_bytes().len() != algorithm.byte_length() {
        return Err(invalid());
    }
    imprint
        .finish((algorithm, value.as_bytes()))
        .map_err(|_| invalid())
}

fn signature_algorithm(
    algorithm: AlgorithmIdentifierRef<'_>,
    digest_name: &str,
) -> Result<CertificateSignatureAlgorithm, String> {
    if algorithm.oid.to_string() == "1.2.840.113549.1.1.1" {
        if algorithm
            .parameters
            .is_some_and(|parameter| !parameter.is_null())
        {
            return Err(invalid());
        }
        return Ok(opc_signature_certificate::cms_rsa_algorithm(digest_name));
    }
    let parameters = algorithm
        .parameters
        .map(|value| value.to_der())
        .transpose()
        .map_err(|_| invalid())?;
    let result = opc_signature_certificate::certificate_verification_algorithm(
        &algorithm.oid.to_string(),
        parameters.as_deref(),
    )?
    .ok_or_else(|| unsupported("CMS signature algorithm"))?;
    if result.hash != digest_name {
        return Err(invalid());
    }
    Ok(result)
}

struct CertificateId<'data> {
    digest: DigestAlgorithm,
    hash: &'data [u8],
    issuer: Option<Vec<GeneralName>>,
    serial: Option<&'data [u8]>,
}

fn certificate_ids<'data>(
    value: AnyRef<'data>,
    oid: ObjectIdentifier,
) -> Result<Vec<CertificateId<'data>>, String> {
    let mut fields = reader(value, Tag::Sequence)?;
    let mut ids = reader(decode(&mut fields)?, Tag::Sequence)?;
    let mut result = Vec::new();
    while !ids.is_finished() {
        let mut cert = reader(decode(&mut ids)?, Tag::Sequence)?;
        if result.len() >= 32 {
            return Err(invalid());
        }
        let algorithm = if oid == ESS_V1 {
            DigestAlgorithm::Sha1
        } else if cert.peek_tag().map_err(|_| invalid())? == Tag::Sequence {
            digest(decode(&mut cert)?)?.0
        } else {
            DigestAlgorithm::Sha256
        };
        let hash: OctetStringRef<'_> = decode(&mut cert)?;
        let (issuer, serial) = if cert.is_finished() {
            (None, None)
        } else {
            let mut issuer = reader(decode(&mut cert)?, Tag::Sequence)?;
            let names: Vec<GeneralName> = decode(&mut issuer)?;
            let serial: UintRef<'_> = decode(&mut issuer)?;
            issuer.finish(()).map_err(|_| invalid())?;
            (Some(names), Some(serial.as_bytes()))
        };
        cert.finish(()).map_err(|_| invalid())?;
        result.push(CertificateId {
            digest: algorithm,
            hash: hash.as_bytes(),
            issuer,
            serial,
        });
    }
    if result.is_empty() {
        return Err(invalid());
    }
    // Policies in SigningCertificate are optional policy information, not
    // authorization to trust the signer's certificate.
    optional(&mut fields, Tag::Sequence)?;
    fields.finish(result).map_err(|_| invalid())
}

fn signed_attributes<'data>(
    value: AnyRef<'data>,
    content_type: ObjectIdentifier,
    expected_digest: &[u8],
    require_certificate_binding: bool,
) -> Result<(Vec<Vec<CertificateId<'data>>>, bool), String> {
    let mut attributes = reader(value, context(TagNumber::N0, true))?;
    let mut seen = BTreeSet::new();
    let mut previous: &[u8] = &[];
    let mut ids = Vec::new();
    let mut digest_valid = false;
    while !attributes.is_finished() {
        let bytes = attributes.tlv_bytes().map_err(|_| invalid())?;
        if previous >= bytes || seen.len() >= 32 {
            return Err(invalid());
        }
        previous = bytes;
        let mut attr = reader(
            AnyRef::from_der(bytes).map_err(|_| invalid())?,
            Tag::Sequence,
        )?;
        let oid: ObjectIdentifier = decode(&mut attr)?;
        if !seen.insert(oid) {
            return Err(invalid());
        }
        let values: AnyRef<'_> = decode(&mut attr)?;
        if values.tag() != Tag::Set || values.value().is_empty() {
            return Err(invalid());
        }
        match oid {
            CONTENT_TYPE if one::<ObjectIdentifier>(values, Tag::Set)? != content_type => {
                return Err(invalid());
            }
            MESSAGE_DIGEST => {
                let recorded = one::<OctetStringRef<'_>>(values, Tag::Set)?.as_bytes();
                if recorded.len() != expected_digest.len() {
                    return Err(invalid());
                }
                digest_valid = recorded == expected_digest;
            }
            ESS_V1 | ESS_V2 => ids.push(certificate_ids(one(values, Tag::Set)?, oid)?),
            _ => {}
        }
        attr.finish(()).map_err(|_| invalid())?;
    }
    if !seen.contains(&CONTENT_TYPE)
        || !seen.contains(&MESSAGE_DIGEST)
        || require_certificate_binding && ids.is_empty()
    {
        return Err(invalid());
    }
    Ok((ids, digest_valid))
}

#[derive(PartialEq, Eq)]
enum SignerId<'data> {
    Certificate {
        issuer: Vec<u8>,
        serial: &'data [u8],
    },
    SubjectKey(&'data [u8]),
}

fn signer_id(value: AnyRef<'_>, version: u32) -> Result<SignerId<'_>, String> {
    if value.tag() == context(TagNumber::N0, false)
        && version == 3
        && (1..=128).contains(&value.value().len())
    {
        return Ok(SignerId::SubjectKey(value.value()));
    }
    if version != 1 {
        return Err(invalid());
    }
    let mut fields = reader(value, Tag::Sequence)?;
    let issuer: Name = decode(&mut fields)?;
    let serial: UintRef<'_> = decode(&mut fields)?;
    fields.finish(()).map_err(|_| invalid())?;
    Ok(SignerId::Certificate {
        issuer: issuer.to_der().map_err(|_| invalid())?,
        serial: serial.as_bytes(),
    })
}

impl SignerId<'_> {
    fn matches(&self, certificate: &CertificateInfo) -> bool {
        match self {
            Self::Certificate { issuer, serial } => {
                certificate.issuer_der == *issuer
                    && serial_equal(&certificate.serial_number, serial)
            }
            Self::SubjectKey(key) => certificate
                .extensions
                .subject_key_id
                .as_deref()
                .is_some_and(|present| present == opc_signature_certificate::hex(key)),
        }
    }
}

fn serial_equal(left: &str, right: &[u8]) -> bool {
    left.trim_start_matches('0') == opc_signature_certificate::hex(right).trim_start_matches('0')
}

fn name_matches(name: &GeneralName, expected: &[u8]) -> bool {
    matches!(name, GeneralName::DirectoryName(value) if value.to_der().is_ok_and(|bytes| bytes == expected))
}

fn certificate_id_matches(cert: &CertificateInfo, id: &CertificateId<'_>) -> bool {
    id.digest.digest(&cert.der) == id.hash
        && id
            .serial
            .is_none_or(|serial| serial_equal(&cert.serial_number, serial))
        && id.issuer.as_ref().is_none_or(|names| {
            names
                .iter()
                .any(|name| name_matches(name, &cert.issuer_der))
        })
}

fn authority_matches(authority: &GeneralName, cert: &CertificateInfo) -> bool {
    name_matches(authority, &cert.subject_der)
        || Certificate::from_der(&cert.der)
            .ok()
            .and_then(|native| {
                native
                    .tbs_certificate
                    .get::<SubjectAltName>()
                    .ok()
                    .flatten()
            })
            .is_some_and(|(_, names)| names.0.contains(authority))
}

/// Interpret a DER TimeStampToken. Verify that the canonical Office
/// SignatureValue is imprinted, the CMS attributes bind TSTInfo, and the
/// selected signer matches CMS and ESS identities. Issuer signatures and the
/// signer public-key proof remain separate steps.
pub fn inspect(
    input: &[u8],
    signature_xml: &[u8],
    working_budget: usize,
) -> Result<TimestampMaterial, String> {
    inspect_with_certificates(
        input,
        TimestampInput::Bytes(signature_xml),
        Vec::new(),
        working_budget,
    )
}

/// The expected input is reconstructed from the signature or its archived digest.
#[non_exhaustive]
pub enum TimestampInput<'data> {
    Bytes(&'data [u8]),
    Imprint(&'data [u8]),
}

/// Resolve the signed CMS identity against embedded and supplied public certificates.
pub fn inspect_with_certificates(
    input: &[u8],
    expected: TimestampInput<'_>,
    supplemental: Vec<CertificateInfo>,
    working_budget: usize,
) -> Result<TimestampMaterial, String> {
    if matches!(expected, TimestampInput::Bytes(bytes) if bytes.is_empty() || bytes.len() > TIMESTAMP_INPUT_LIMIT)
    {
        return Err(
            "SIGNATURE_TIMESTAMP_BUDGET: timestamp input exceeds its working budget".into(),
        );
    }
    inspect_material(
        input,
        supplemental,
        working_budget,
        |algorithm, declared| match expected {
            TimestampInput::Bytes(bytes) => algorithm.digest(bytes) == declared,
            TimestampInput::Imprint(digest) => digest == declared,
        },
    )
}

pub(crate) fn archive_digest(
    input: &[u8],
    parts: impl FnOnce(&mut dyn FnMut(&[u8])) -> Result<(), String>,
) -> Result<Vec<u8>, String> {
    if input.is_empty() || input.len() > TIMESTAMP_BYTE_LIMIT {
        return Err("SIGNATURE_TIMESTAMP_BUDGET: archive timestamp size exceeds its budget".into());
    }
    let payload = cms_payload(input)?;
    let mut info = reader(
        AnyRef::from_der(payload.content).map_err(|_| invalid())?,
        Tag::Sequence,
    )?;
    let (algorithm, expected) = message_imprint(&mut info)?;
    let digest = algorithm.digest_parts(parts)?;
    if digest != expected {
        return Err(invalid());
    }
    Ok(digest)
}

struct CmsPayload<'data> {
    data: SliceReader<'data>,
    hash: DigestAlgorithm,
    digest_name: &'static str,
    content: &'data [u8],
}

fn signed_data(input: &[u8]) -> Result<SliceReader<'_>, String> {
    let mut wrapper = reader(
        AnyRef::from_der(input).map_err(|_| invalid())?,
        Tag::Sequence,
    )?;
    if decode::<ObjectIdentifier>(&mut wrapper)? != CMS_SIGNED_DATA {
        return Err(invalid());
    }
    let content: AnyRef<'_> = one(decode(&mut wrapper)?, context(TagNumber::N0, true))?;
    wrapper.finish(()).map_err(|_| invalid())?;
    reader(content, Tag::Sequence)
}

fn cms_payload(input: &[u8]) -> Result<CmsPayload<'_>, String> {
    let mut data = signed_data(input)?;
    if decode::<u32>(&mut data)? != 3 {
        return Err(unsupported("CMS SignedData version"));
    }
    let digest_algorithm: AlgorithmIdentifierRef<'_> = one(decode(&mut data)?, Tag::Set)?;
    let (hash, digest_name) = digest(digest_algorithm)?;
    let mut payload = reader(decode(&mut data)?, Tag::Sequence)?;
    if decode::<ObjectIdentifier>(&mut payload)? != TST_INFO {
        return Err(invalid());
    }
    let content: OctetStringRef<'_> = one(decode(&mut payload)?, context(TagNumber::N0, true))?;
    payload.finish(()).map_err(|_| invalid())?;
    Ok(CmsPayload {
        data,
        hash,
        digest_name,
        content: content.as_bytes(),
    })
}

fn embedded_certificates(data: &mut SliceReader<'_>) -> Result<Vec<CertificateInfo>, String> {
    let mut certificates = Vec::new();
    if let Some(values) = optional(data, context(TagNumber::N0, true))? {
        let mut set = reader(values, context(TagNumber::N0, true))?;
        while !set.is_finished() {
            if certificates.len() >= 32 {
                return Err(invalid());
            }
            let der = set.tlv_bytes().map_err(|_| invalid())?;
            certificates.push(opc_signature_certificate::parse_certificate(der)?);
        }
    }
    Ok(certificates)
}

fn signed_attributes_der(attributes: AnyRef<'_>) -> Result<Vec<u8>, String> {
    AnyRef::new(Tag::Set, attributes.value())
        .and_then(|set| set.to_der())
        .map_err(|_| invalid())
}

/// The largest CMS reservation accepted for a detached PDF signature.
pub const DETACHED_CMS_BYTE_LIMIT: usize = 1024 * 1024;

/// Result of validating the DER envelope and its unsigned document digest.
#[derive(Debug, PartialEq, Eq)]
#[non_exhaustive]
pub enum DetachedCmsError {
    Invalid,
    Unsupported,
    Budget,
}

impl From<String> for DetachedCmsError {
    fn from(value: String) -> Self {
        if value.starts_with("SIGNATURE_UNSUPPORTED_") {
            Self::Unsupported
        } else {
            Self::Invalid
        }
    }
}

/// Verified attribute bindings and public material for the signer-key check.
/// This stage leaves cryptographic proof and certificate trust to the caller.
#[derive(Debug)]
#[non_exhaustive]
pub struct DetachedCmsMaterial {
    pub digest_valid: bool,
    pub algorithm: CertificateSignatureAlgorithm,
    pub signed_attributes: Vec<u8>,
    pub signature: Vec<u8>,
    pub signer: CertificateInfo,
    /// Other embedded certificates are untrusted issuer candidates.
    pub candidates: Vec<CertificateInfo>,
}

/// Validate a single-signer detached CMS over ordered byte slices. The input
/// may include trailing zero bytes from a reserved PDF Contents field.
pub fn inspect_detached_cms(
    input: &[u8],
    signed_parts: &[&[u8]],
    require_certificate_binding: bool,
    working_budget: usize,
) -> Result<DetachedCmsMaterial, DetachedCmsError> {
    if input.is_empty()
        || input.len() > DETACHED_CMS_BYTE_LIMIT
        || input.len().saturating_mul(24).saturating_add(65_536) > working_budget
    {
        return Err(DetachedCmsError::Budget);
    }
    let mut envelope = SliceReader::new(input).map_err(|_| DetachedCmsError::Invalid)?;
    let der = envelope
        .tlv_bytes()
        .map_err(|_| DetachedCmsError::Invalid)?;
    if input[der.len()..].iter().any(|byte| *byte != 0) {
        return Err(DetachedCmsError::Invalid);
    }
    let mut data = signed_data(der)?;
    if !matches!(decode::<u32>(&mut data)?, 1 | 3) {
        return Err(DetachedCmsError::Unsupported);
    }
    let mut digest_set = reader(decode(&mut data)?, Tag::Set)?;
    let digest_identifier: AlgorithmIdentifierRef<'_> = decode(&mut digest_set)?;
    if !digest_set.is_finished() {
        return Err(DetachedCmsError::Unsupported);
    }
    let (hash, digest_name) = digest(digest_identifier)?;
    let mut payload = reader(decode(&mut data)?, Tag::Sequence)?;
    if decode::<ObjectIdentifier>(&mut payload)? != CMS_DATA || !payload.is_finished() {
        return Err(DetachedCmsError::Unsupported);
    }
    let mut certificates = embedded_certificates(&mut data)?;
    optional(&mut data, context(TagNumber::N1, true))?;
    let mut signers = reader(decode(&mut data)?, Tag::Set)?;
    data.finish(()).map_err(|_| DetachedCmsError::Invalid)?;
    let mut signer = reader(decode(&mut signers)?, Tag::Sequence)?;
    if !signers.is_finished() {
        return Err(DetachedCmsError::Unsupported);
    }
    let version = decode(&mut signer)?;
    let id = signer_id(decode(&mut signer)?, version)?;
    let signer_digest: AlgorithmIdentifierRef<'_> = decode(&mut signer)?;
    if digest(signer_digest)?.0 != hash {
        return Err(DetachedCmsError::Invalid);
    }
    let attributes = optional(&mut signer, context(TagNumber::N0, true))?
        .ok_or(DetachedCmsError::Unsupported)?;
    if attributes.value().len() > 64 * 1024 {
        return Err(DetachedCmsError::Budget);
    }
    let computed = hash.digest_parts(|hash| {
        for part in signed_parts {
            hash(part);
        }
        Ok(())
    })?;
    let (identities, digest_valid) =
        signed_attributes(attributes, CMS_DATA, &computed, require_certificate_binding)?;
    let algorithm = signature_algorithm(decode(&mut signer)?, digest_name)?;
    let signature: OctetStringRef<'_> = decode(&mut signer)?;
    optional(&mut signer, context(TagNumber::N1, true))?;
    signer.finish(()).map_err(|_| DetachedCmsError::Invalid)?;
    if !(1..=16 * 1024).contains(&signature.as_bytes().len()) {
        return Err(DetachedCmsError::Invalid);
    }
    let mut matching = certificates.iter().enumerate().filter(|(_, certificate)| {
        id.matches(certificate)
            && identities
                .iter()
                .all(|ids| certificate_id_matches(certificate, &ids[0]))
    });
    let (index, signer) = matching.next().ok_or(DetachedCmsError::Invalid)?;
    if matching.any(|(_, candidate)| candidate.fingerprint_sha256 != signer.fingerprint_sha256) {
        return Err(DetachedCmsError::Invalid);
    }
    let signature = signature.as_bytes();
    let signature = if algorithm.name == "ECDSA" {
        let coordinates = match signer.named_curve.as_deref() {
            Some("1.2.840.10045.3.1.7") => 32,
            Some("1.3.132.0.34") => 48,
            Some("1.3.132.0.35") => 66,
            _ => return Err(DetachedCmsError::Unsupported),
        };
        opc_signature_certificate::ecdsa_der_to_raw(signature, coordinates)?
    } else {
        signature.to_vec()
    };
    Ok(DetachedCmsMaterial {
        digest_valid,
        algorithm,
        signed_attributes: signed_attributes_der(attributes)?,
        signature,
        signer: certificates.swap_remove(index),
        candidates: certificates,
    })
}

fn inspect_material(
    input: &[u8],
    supplemental: Vec<CertificateInfo>,
    working_budget: usize,
    valid_imprint: impl FnOnce(DigestAlgorithm, &[u8]) -> bool,
) -> Result<TimestampMaterial, String> {
    if input.is_empty()
        || input.len() > TIMESTAMP_BYTE_LIMIT
        || input.len().saturating_mul(24).saturating_add(65536) > working_budget
    {
        return Err("SIGNATURE_TIMESTAMP_BUDGET: timestamp exceeds its working budget".into());
    }
    let CmsPayload {
        mut data,
        hash,
        digest_name,
        content,
    } = cms_payload(input)?;
    let stamp = tst_info(content, valid_imprint)?;

    let mut certificates = embedded_certificates(&mut data)?;
    let embedded_certificate_count = certificates.len();
    if !supplemental.is_empty() {
        let mut seen = certificates
            .iter()
            .map(|certificate| certificate.fingerprint_sha256.clone())
            .collect::<BTreeSet<_>>();
        for certificate in supplemental {
            if !seen.insert(certificate.fingerprint_sha256.clone()) {
                continue;
            }
            if certificates.len() >= 64 {
                return Err(invalid());
            }
            certificates.push(certificate);
        }
    }
    let mut revocation_lists = Vec::new();
    let mut ocsp_responses = Vec::new();
    if let Some(values) = optional(&mut data, context(TagNumber::N1, true))? {
        let mut set = reader(values, context(TagNumber::N1, true))?;
        let mut count = 0;
        while !set.is_finished() {
            count += 1;
            if count > crate::opc_signature_crl::CRL_COUNT_LIMIT {
                return Err(invalid());
            }
            let tag = set.peek_tag().map_err(|_| invalid())?;
            if tag == Tag::Sequence {
                revocation_lists.push(set.tlv_bytes().map_err(|_| invalid())?.to_vec());
            } else if tag == context(TagNumber::N1, true) {
                let mut other = reader(decode(&mut set)?, tag)?;
                let format: ObjectIdentifier = decode(&mut other)?;
                let value = other.tlv_bytes().map_err(|_| invalid())?;
                other.finish(()).map_err(|_| invalid())?;
                if format == CMS_OCSP && value.len() <= opc_signature_ocsp::RESPONSE_BYTE_LIMIT {
                    ocsp_responses.push(value.to_vec());
                }
            } else {
                return Err(invalid());
            }
        }
    }
    let signer: AnyRef<'_> = one(decode(&mut data)?, Tag::Set)?;
    data.finish(()).map_err(|_| invalid())?;
    let mut signer = reader(signer, Tag::Sequence)?;
    let version = decode(&mut signer)?;
    let id = signer_id(decode(&mut signer)?, version)?;
    let signer_digest: AlgorithmIdentifierRef<'_> = decode(&mut signer)?;
    if digest(signer_digest)?.0 != hash {
        return Err(invalid());
    }
    let attributes = decode(&mut signer)?;
    let (certificate_ids, digest_valid) =
        signed_attributes(attributes, TST_INFO, &hash.digest(content), true)?;
    if !digest_valid {
        return Err(invalid());
    }
    let algorithm = signature_algorithm(decode(&mut signer)?, digest_name)?;
    let signature: OctetStringRef<'_> = decode(&mut signer)?;
    optional(&mut signer, context(TagNumber::N1, true))?;
    signer.finish(()).map_err(|_| invalid())?;
    if signature.as_bytes().is_empty() || signature.as_bytes().len() > 16 * 1024 {
        return Err(invalid());
    }
    let signer_index = certificates
        .iter()
        .position(|certificate| {
            id.matches(certificate)
                && certificate_ids
                    .iter()
                    .all(|ids| certificate_id_matches(certificate, &ids[0]))
                && stamp
                    .authority
                    .as_ref()
                    .is_none_or(|name| authority_matches(name, certificate))
        })
        .ok_or_else(invalid)?;
    // Additional signed ESS identities restrict the candidate path. Without an
    // exact path constraint implementation, reject this profile explicitly.
    if certificate_ids.iter().any(|ids| ids.len() > 1) {
        return Err(unsupported("additional ESS certificate path constraints"));
    }
    let signed_attributes = signed_attributes_der(attributes)?;
    Ok(TimestampMaterial {
        generated_at_ms: stamp.generated_at_ms,
        signed_attributes,
        signature: signature.as_bytes().to_vec(),
        algorithm,
        certificates,
        embedded_certificate_count,
        signer_index,
        revocation_lists,
        ocsp_responses,
        nonce: stamp.nonce.map(<[u8]>::to_vec),
        imprint_algorithm: stamp.imprint_algorithm,
    })
}

#[cfg(test)]
mod tests {
    use der::asn1::AnyRef;
    use der::{Decode, Encode, Reader, Tag, TagNumber};

    use super::{
        TimestampInput, TimestampRequest, archive_digest, checked_response, inspect,
        inspect_with_certificates, request,
    };
    use crate::opc_signature_certificate;

    const SIGNATURE: &[u8] =
        br#"<SignatureValue xmlns="http://www.w3.org/2000/09/xmldsig#">YWJj</SignatureValue>"#;
    const OPENSSL_QUERY: &[u8] =
        include_bytes!("../../tests/fixtures/office-signatures/request.tsq");
    const OPENSSL_RESPONSE: &[u8] =
        include_bytes!("../../tests/fixtures/office-signatures/response.tsr");
    const NONCE: [u8; 16] = [
        0, 0, 0, 0, 0, 0, 0, 0, 0xe3, 0xeb, 0x68, 0xe2, 0x1d, 0x5f, 0x41, 0x1a,
    ];

    #[test]
    fn rfc3161_response_binds_nonce_canonical_signature_and_ess_identity() {
        let token = checked_response(OPENSSL_RESPONSE, SIGNATURE, &NONCE, 2_000_000)
            .expect("independent RFC 3161 fixture should match its request");
        let material =
            inspect(token, SIGNATURE, 2_000_000).expect("CMS material and signer should resolve");
        assert_eq!(
            material.generated_at_ms % 1000,
            146,
            "fractional TSA time must survive DER decoding"
        );
        assert_eq!(material.algorithm.hash, "SHA-256");
        assert_eq!(
            material.certificates[material.signer_index].subject,
            "CN=Office Timestamp Fixture"
        );
        assert_eq!(material.signature.len(), 256);
        assert_eq!(
            material.signed_attributes.first(),
            Some(&0x31),
            "CMS signs the DER SET OF attributes"
        );
        assert!(
            inspect(token, b"tampered SignatureValue", 2_000_000).is_err(),
            "the imprint binds the exact canonical XML"
        );
        assert!(
            checked_response(OPENSSL_RESPONSE, SIGNATURE, &[1; 16], 2_000_000).is_err(),
            "unrelated responses must fail nonce validation"
        );
        assert!(
            checked_response(OPENSSL_RESPONSE, SIGNATURE, &NONCE, 4096).is_err(),
            "TSP parsing is bounded"
        );

        let expected = TimestampRequest::from_der(OPENSSL_QUERY).expect("OpenSSL query");
        let encoded = request(SIGNATURE, &NONCE).expect("generate RFC 3161 request");
        let generated = TimestampRequest::from_der(&encoded).expect("generated DER query");
        assert_eq!(generated.version, 1);
        assert_eq!(
            generated.imprint.algorithm.oid,
            expected.imprint.algorithm.oid
        );
        assert_eq!(
            generated.imprint.message.as_bytes(),
            expected.imprint.message.as_bytes()
        );
        assert_eq!(generated.nonce.as_bytes(), expected.nonce.as_bytes());
        assert!(
            generated.certificate_requested,
            "a usable timestamp must include the signer certificate"
        );
    }

    #[test]
    fn timestamp_validation_data_can_supply_the_signer_certificate() {
        let token = checked_response(OPENSSL_RESPONSE, SIGNATURE, &NONCE, 2_000_000)
            .expect("public OpenSSL fixture");
        let envelope = AnyRef::from_der(token).expect("DER content info");
        let mut fields = super::reader(envelope, Tag::Sequence).expect("content info sequence");
        let oid = fields.tlv_bytes().expect("CMS content type");
        let wrapper: AnyRef<'_> = fields.decode().expect("explicit SignedData");
        let signed_data = AnyRef::from_der(wrapper.value()).expect("inner SignedData");
        let mut fields = super::reader(signed_data, Tag::Sequence).expect("SignedData sequence");
        let mut contents = Vec::new();
        for _ in 0..3 {
            contents.extend(fields.tlv_bytes().expect("CMS header"));
        }
        assert_eq!(
            fields.peek_tag().expect("next field"),
            super::context(TagNumber::N0, true)
        );
        fields
            .tlv_bytes()
            .expect("skip unsigned certificate choices");
        while !fields.is_finished() {
            contents.extend(
                fields
                    .tlv_bytes()
                    .expect("retain signed attributes and signature"),
            );
        }
        let data = AnyRef::new(Tag::Sequence, &contents)
            .and_then(|value| value.to_der())
            .expect("certificate-free SignedData");
        let wrapped = AnyRef::new(super::context(TagNumber::N0, true), &data)
            .and_then(|value| value.to_der())
            .expect("explicit CMS data");
        let outer = [oid, wrapped.as_slice()].concat();
        let detached = AnyRef::new(Tag::Sequence, &outer)
            .and_then(|value| value.to_der())
            .expect("certificate-free timestamp token");
        assert!(
            inspect(&detached, SIGNATURE, 2_000_000).is_err(),
            "a CMS token with no candidate cannot select a signer"
        );
        let extra = opc_signature_certificate::parse_certificate(include_bytes!(
            "../../tests/fixtures/office-signatures/tsa.der"
        ))
        .expect("attached certificate");
        assert!(
            inspect_with_certificates(
                &detached,
                TimestampInput::Bytes(SIGNATURE),
                vec![extra],
                2_000_000
            )
            .is_ok(),
            "the attached certificate must satisfy the unchanged CMS and ESS identity"
        );
    }

    #[test]
    fn archive_imprint_matches_independent_timestamp_for_streamed_inputs() {
        let token = checked_response(OPENSSL_RESPONSE, SIGNATURE, &NONCE, 2_000_000)
            .expect("public OpenSSL fixture");
        let expected = archive_digest(token, |write| {
            for chunk in SIGNATURE.chunks(7) {
                write(chunk);
            }
            Ok(())
        })
        .expect("streaming digest matches the independent RFC 3161 imprint");
        assert!(
            inspect_with_certificates(
                token,
                TimestampInput::Imprint(&expected),
                Vec::new(),
                2_000_000
            )
            .is_ok(),
            "the short digest retains all certificate verification material"
        );
        assert!(
            archive_digest(token, |write| {
                write(b"changed");
                Ok(())
            })
            .is_err(),
            "modified archive input cannot match the timestamp"
        );
    }
}
