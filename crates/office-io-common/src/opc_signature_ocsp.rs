//! RFC 6960 response material for the Office certificate path verifier.
//! Certificate identity fields bind to the actual validated path in the Worker.

use std::collections::BTreeSet;

use der::asn1::{AnyRef, BitStringRef, GeneralizedTime, ObjectIdentifier, OctetStringRef, UintRef};
use der::{Decode, Encode, Reader, Sequence, SliceReader, Tag, TagNumber, Tagged};
use pkcs8::AlgorithmIdentifierRef;
use serde::Serialize;
use x509_cert::ext::pkix::CrlReason;
use x509_cert::name::Name;

use crate::opc_signature_certificate;
use crate::opc_signature_certificate::{CertificateInfo, CertificateSignatureAlgorithm, DigestAlgorithm};
use crate::opc_signature_crl_scope;

pub const RESPONSE_BYTE_LIMIT: usize = 512 * 1024;
pub const RESPONSE_COUNT_LIMIT: usize = 16;
const STATUS_LIMIT: usize = 1024;
const BASIC_OCSP: ObjectIdentifier = ObjectIdentifier::new_unwrap("1.3.6.1.5.5.7.48.1.1");

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
enum Status {
    Good,
    Revoked,
    Unknown,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct OcspStatus {
    algorithm: &'static str,
    issuer_name_hash: String,
    issuer_key_hash: String,
    serial_number: String,
    status: Status,
    this_update: u64,
    next_update: Option<u64>,
    revoked_at: Option<u64>,
    revocation_reason: Option<u32>,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct OcspMetadata {
    responder_name_id: Option<String>,
    responder_key_hash: Option<String>,
    produced_at: u64,
    algorithm: Option<CertificateSignatureAlgorithm>,
    statuses: Vec<OcspStatus>,
}

#[non_exhaustive]
pub struct OcspMaterial {
    pub info: OcspMetadata,
    pub tbs: Vec<u8>,
    pub signature: Vec<u8>,
    pub certificates: Vec<CertificateInfo>,
}

#[derive(Sequence)]
struct Extension<'data> {
    oid: ObjectIdentifier,
    #[asn1(default = "Default::default")]
    critical: bool,
    value: OctetStringRef<'data>,
}

fn invalid() -> String {
    "SIGNATURE_INVALID_OCSP: malformed or inconsistent OCSP response".into()
}

fn context(number: TagNumber, constructed: bool) -> Tag {
    Tag::ContextSpecific { constructed, number }
}

fn reader(value: AnyRef<'_>, tag: Tag) -> Result<SliceReader<'_>, String> {
    if value.tag() != tag {
        return Err(invalid());
    }
    SliceReader::new(value.value()).map_err(|_| invalid())
}

fn decode<'data, T: Decode<'data>>(input: &mut SliceReader<'data>) -> Result<T, String> {
    input.decode().map_err(|_| invalid())
}

fn optional<'data>(input: &mut SliceReader<'data>, tag: Tag) -> Result<Option<AnyRef<'data>>, String> {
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

fn time(value: GeneralizedTime) -> u64 {
    value.to_unix_duration().as_secs()
}

fn inner_response(input: &[u8]) -> Result<AnyRef<'_>, String> {
    let root = AnyRef::from_der(input).map_err(|_| invalid())?;
    let mut message = reader(root, Tag::Sequence)?;
    // XAdES producers can retain a BasicOCSPResponse or its outer envelope.
    if message.peek_tag().map_err(|_| invalid())? == Tag::Sequence {
        return Ok(root);
    }
    let status: AnyRef<'_> = decode(&mut message)?;
    if status.tag() != Tag::Enumerated || status.value() != [0] {
        return Err("SIGNATURE_OCSP_UNAVAILABLE: the responder returned no certificate status".into());
    }
    let response: AnyRef<'_> = one(decode(&mut message)?, context(TagNumber::N0, true))?;
    message.finish(()).map_err(|_| invalid())?;
    let mut value = reader(response, Tag::Sequence)?;
    if decode::<ObjectIdentifier>(&mut value)? != BASIC_OCSP {
        return Err("SIGNATURE_UNSUPPORTED_OCSP: unsupported response type".into());
    }
    let response: OctetStringRef<'_> = decode(&mut value)?;
    value.finish(()).map_err(|_| invalid())?;
    AnyRef::from_der(response.as_bytes()).map_err(|_| invalid())
}

fn extensions(value: AnyRef<'_>) -> Result<(), String> {
    let sequence: AnyRef<'_> = one(value, context(TagNumber::N1, true))?;
    let mut input = reader(sequence, Tag::Sequence)?;
    let mut seen = BTreeSet::new();
    if input.is_finished() {
        return Err(invalid());
    }
    while !input.is_finished() {
        let extension: Extension<'_> = decode(&mut input)?;
        if seen.len() >= 32 || !seen.insert(extension.oid) {
            return Err(invalid());
        }
        let bytes = extension.value.as_bytes();
        match extension.oid.to_string().as_str() {
            "1.3.6.1.5.5.7.48.1.2" => {
                let nonce = OctetStringRef::from_der(bytes).map_err(|_| invalid())?;
                if !(1..=128).contains(&nonce.as_bytes().len()) {
                    return Err(invalid());
                }
            }
            "1.3.6.1.5.5.7.48.1.6" => {
                // Retention information alone does not grant historical good
                // status outside the signed thisUpdate/nextUpdate interval.
                GeneralizedTime::from_der(bytes).map_err(|_| invalid())?;
            }
            "1.3.6.1.5.5.7.48.1.9" => {
                if bytes != [0x05, 0x00] {
                    return Err(invalid());
                }
            }
            _ if extension.critical => return Err(format!("SIGNATURE_UNSUPPORTED_OCSP: critical extension {}", extension.oid)),
            _ => {}
        }
    }
    Ok(())
}

fn cert_status(value: AnyRef<'_>) -> Result<(Status, Option<u64>, Option<u32>), String> {
    if value.tag() == context(TagNumber::N0, false) && value.value().is_empty() {
        return Ok((Status::Good, None, None));
    }
    if value.tag() == context(TagNumber::N2, false) && value.value().is_empty() {
        return Ok((Status::Unknown, None, None));
    }
    let mut fields = reader(value, context(TagNumber::N1, true))?;
    let revoked_at = time(decode(&mut fields)?);
    let reason = optional(&mut fields, context(TagNumber::N0, true))?
        .map(|value| one::<CrlReason>(value, context(TagNumber::N0, true)))
        .transpose()?;
    if matches!(reason, Some(CrlReason::RemoveFromCRL)) {
        return Err(invalid());
    }
    fields.finish((Status::Revoked, Some(revoked_at), reason.map(|reason| reason as u32))).map_err(|_| invalid())
}

fn single_response(value: AnyRef<'_>, produced_at: u64) -> Result<OcspStatus, String> {
    let mut fields = reader(value, Tag::Sequence)?;
    let mut id = reader(decode(&mut fields)?, Tag::Sequence)?;
    let algorithm: AlgorithmIdentifierRef<'_> = decode(&mut id)?;
    if algorithm.parameters.is_some_and(|value| !value.is_null()) {
        return Err(invalid());
    }
    let algorithm = DigestAlgorithm::from_oid(&algorithm.oid.to_string())
        .ok_or("SIGNATURE_UNSUPPORTED_OCSP: CertID digest algorithm")?;
    let name: OctetStringRef<'_> = decode(&mut id)?;
    let key: OctetStringRef<'_> = decode(&mut id)?;
    let serial: UintRef<'_> = decode(&mut id)?;
    id.finish(()).map_err(|_| invalid())?;
    if name.as_bytes().len() != algorithm.byte_length() || key.as_bytes().len() != algorithm.byte_length()
        || serial.as_bytes().is_empty() || serial.as_bytes().len() > 20
    {
        return Err(invalid());
    }
    let (status, revoked_at, revocation_reason) = cert_status(decode(&mut fields)?)?;
    let this_update = time(decode(&mut fields)?);
    let next_update = optional(&mut fields, context(TagNumber::N0, true))?
        .map(|value| one::<GeneralizedTime>(value, context(TagNumber::N0, true)).map(time))
        .transpose()?;
    if this_update > produced_at || next_update.is_some_and(|next| next < this_update || next < produced_at)
        || revoked_at.is_some_and(|revoked| revoked > this_update)
    {
        return Err(invalid());
    }
    if let Some(value) = optional(&mut fields, context(TagNumber::N1, true))? {
        extensions(value)?;
    }
    fields.finish(OcspStatus {
        algorithm: algorithm.name(),
        issuer_name_hash: opc_signature_certificate::hex(name.as_bytes()),
        issuer_key_hash: opc_signature_certificate::hex(key.as_bytes()),
        serial_number: opc_signature_certificate::hex(serial.as_bytes()),
        status, this_update, next_update, revoked_at, revocation_reason,
    }).map_err(|_| invalid())
}

/// Extract signed response material. This function does not make a trust
/// decision, even when a response contains an explicit certificate status.
pub fn inspect(input: &[u8], budget: usize) -> Result<OcspMaterial, String> {
    if input.is_empty() || input.len() > RESPONSE_BYTE_LIMIT
        || input.len().saturating_mul(24).saturating_add(65536) > budget
    {
        return Err("SIGNATURE_OCSP_BUDGET: response exceeds its working budget".into());
    }
    let mut basic = reader(inner_response(input)?, Tag::Sequence)?;
    let tbs = basic.tlv_bytes().map_err(|_| invalid())?;
    let mut response = reader(AnyRef::from_der(tbs).map_err(|_| invalid())?, Tag::Sequence)?;
    if let Some(version) = optional(&mut response, context(TagNumber::N0, true))? {
        if one::<u32>(version, context(TagNumber::N0, true))? != 0 {
            return Err("SIGNATURE_UNSUPPORTED_OCSP: response version".into());
        }
    }
    let identity: AnyRef<'_> = decode(&mut response)?;
    let (responder_name_id, responder_key_hash) = match identity.tag() {
        tag if tag == context(TagNumber::N1, true) => {
            let name: Name = one(identity, tag)?;
            let der = name.to_der().map_err(|_| invalid())?;
            (Some(opc_signature_crl_scope::name_id(&der)), None)
        }
        tag if tag == context(TagNumber::N2, true) => {
            let key: OctetStringRef<'_> = one(identity, tag)?;
            if key.as_bytes().len() != DigestAlgorithm::Sha1.byte_length() {
                return Err(invalid());
            }
            (None, Some(opc_signature_certificate::hex(key.as_bytes())))
        }
        _ => return Err(invalid()),
    };
    let produced_at = time(decode(&mut response)?);
    let mut statuses = Vec::new();
    let mut seen = BTreeSet::new();
    let mut rows = reader(decode(&mut response)?, Tag::Sequence)?;
    while !rows.is_finished() {
        if statuses.len() >= STATUS_LIMIT {
            return Err("SIGNATURE_OCSP_BUDGET: too many certificate statuses".into());
        }
        let entry = single_response(decode(&mut rows)?, produced_at)?;
        if !seen.insert((entry.algorithm, entry.issuer_name_hash.clone(), entry.issuer_key_hash.clone(), entry.serial_number.clone())) {
            return Err(invalid());
        }
        statuses.push(entry);
    }
    if statuses.is_empty() {
        return Err(invalid());
    }
    if let Some(value) = optional(&mut response, context(TagNumber::N1, true))? {
        extensions(value)?;
    }
    response.finish(()).map_err(|_| invalid())?;

    let signature_algorithm: AlgorithmIdentifierRef<'_> = decode(&mut basic)?;
    let parameters = signature_algorithm.parameters.map(|value| value.to_der()).transpose().map_err(|_| invalid())?;
    let algorithm = opc_signature_certificate::certificate_verification_algorithm(&signature_algorithm.oid.to_string(), parameters.as_deref())?;
    let signature: BitStringRef<'_> = decode(&mut basic)?;
    let signature = signature.as_bytes().filter(|bytes| !bytes.is_empty() && bytes.len() <= 16 * 1024).ok_or_else(invalid)?;
    let mut certificates = Vec::new();
    if let Some(values) = optional(&mut basic, context(TagNumber::N0, true))? {
        let values: AnyRef<'_> = one(values, context(TagNumber::N0, true))?;
        let mut set = reader(values, Tag::Sequence)?;
        while !set.is_finished() {
            if certificates.len() >= 16 {
                return Err("SIGNATURE_OCSP_BUDGET: too many responder certificates".into());
            }
            certificates.push(opc_signature_certificate::parse_certificate(set.tlv_bytes().map_err(|_| invalid())?)?);
        }
    }
    basic.finish(()).map_err(|_| invalid())?;
    Ok(OcspMaterial {
        info: OcspMetadata { responder_name_id, responder_key_hash, produced_at, algorithm, statuses },
        tbs: tbs.to_vec(), signature: signature.to_vec(), certificates,
    })
}
