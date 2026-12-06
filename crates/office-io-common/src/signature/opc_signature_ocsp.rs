//! RFC 6960 response material for the Office certificate path verifier.
//! Certificate identity fields bind to the actual validated path in the Worker.

use std::collections::BTreeSet;

use der::asn1::{AnyRef, BitStringRef, GeneralizedTime, ObjectIdentifier, OctetStringRef, UintRef};
use der::{Decode, Encode, Reader, Sequence, SliceReader, Tag, TagNumber, Tagged};
use pkcs8::AlgorithmIdentifierRef;
use serde::{Deserialize, Serialize};
use x509_cert::ext::pkix::CrlReason;
use x509_cert::name::Name;

use crate::opc_signature_certificate;
use crate::opc_signature_certificate::{
    CertificateInfo, CertificateSignatureAlgorithm, DigestAlgorithm,
};
use crate::opc_signature_crl_scope;

pub const RESPONSE_BYTE_LIMIT: usize = 512 * 1024;
pub const RESPONSE_COUNT_LIMIT: usize = 16;
const STATUS_LIMIT: usize = 1024;
const BASIC_OCSP: ObjectIdentifier = ObjectIdentifier::new_unwrap("1.3.6.1.5.5.7.48.1.1");
const NONCE: ObjectIdentifier = ObjectIdentifier::new_unwrap("1.3.6.1.5.5.7.48.1.2");
const SHA1: ObjectIdentifier = ObjectIdentifier::new_unwrap("1.3.14.3.2.26");
pub const NONCE_BYTES: usize = 32;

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
    nonce: Option<String>,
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

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct OcspQuery {
    issuer_name_hash: String,
    issuer_key_hash: String,
    serial_number: String,
    nonce: String,
}

#[derive(Sequence)]
struct CertificateId<'data> {
    hash_algorithm: AlgorithmIdentifierRef<'data>,
    issuer_name_hash: OctetStringRef<'data>,
    issuer_key_hash: OctetStringRef<'data>,
    serial_number: UintRef<'data>,
}

#[derive(Sequence)]
struct CertificateRequest<'data> {
    certificate: CertificateId<'data>,
}

#[derive(Sequence)]
struct RequestData<'data> {
    requests: Vec<CertificateRequest<'data>>,
    #[asn1(context_specific = "2", tag_mode = "EXPLICIT")]
    extensions: Vec<Extension<'data>>,
}

#[derive(Sequence)]
struct WireRequest<'data> {
    data: RequestData<'data>,
}

fn exact_hex(value: &str, minimum: usize, maximum: usize) -> Result<Vec<u8>, String> {
    if value.len() % 2 != 0 || !(minimum * 2..=maximum * 2).contains(&value.len()) {
        return Err(invalid());
    }
    let digit = |byte| match byte {
        b'0'..=b'9' => Ok(byte - b'0'),
        b'a'..=b'f' => Ok(byte - b'a' + 10),
        _ => Err(invalid()),
    };
    value
        .as_bytes()
        .chunks_exact(2)
        .map(|pair| Ok((digit(pair[0])? << 4) | digit(pair[1])?))
        .collect()
}

/// Generate one RFC 6960 query with an RFC 9654 nonce. The request carries
/// only the validated certificate pair's CertID and the freshness nonce.
pub fn request(query: &OcspQuery) -> Result<Vec<u8>, String> {
    let issuer_name = exact_hex(&query.issuer_name_hash, 20, 20)?;
    let issuer_key = exact_hex(&query.issuer_key_hash, 20, 20)?;
    let serial = exact_hex(&query.serial_number, 1, 20)?;
    let nonce = exact_hex(&query.nonce, NONCE_BYTES, NONCE_BYTES)?;
    if serial.iter().all(|&byte| byte == 0)
        || serial.len() > 1 && serial[0] == 0
        || nonce.iter().all(|&byte| byte == 0)
    {
        return Err(invalid());
    }
    let encoded_nonce = OctetStringRef::new(&nonce)
        .and_then(|nonce| nonce.to_der())
        .map_err(|_| invalid())?;
    let request = WireRequest {
        data: RequestData {
            requests: vec![CertificateRequest {
                certificate: CertificateId {
                    hash_algorithm: AlgorithmIdentifierRef {
                        oid: SHA1,
                        parameters: Some(AnyRef::NULL),
                    },
                    issuer_name_hash: OctetStringRef::new(&issuer_name).map_err(|_| invalid())?,
                    issuer_key_hash: OctetStringRef::new(&issuer_key).map_err(|_| invalid())?,
                    serial_number: UintRef::new(&serial).map_err(|_| invalid())?,
                },
            }],
            extensions: vec![Extension {
                oid: NONCE,
                critical: false,
                value: OctetStringRef::new(&encoded_nonce).map_err(|_| invalid())?,
            }],
        },
    };
    request.to_der().map_err(|_| invalid())
}

fn invalid() -> String {
    "SIGNATURE_INVALID_OCSP: malformed or inconsistent OCSP response".into()
}

fn context(number: TagNumber, constructed: bool) -> Tag {
    Tag::ContextSpecific {
        constructed,
        number,
    }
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
        return Err(
            "SIGNATURE_OCSP_UNAVAILABLE: the responder returned no certificate status".into(),
        );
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

/// Return the RFC 6960 OCSPResponse required by XAdES RevocationValues.
pub(crate) fn archive_der(input: &[u8]) -> Result<std::borrow::Cow<'_, [u8]>, String> {
    let basic = inner_response(input)?;
    let message = AnyRef::from_der(input).map_err(|_| invalid())?;
    let mut fields = reader(message, Tag::Sequence)?;
    if fields.peek_tag().map_err(|_| invalid())? == Tag::Enumerated {
        return Ok(std::borrow::Cow::Borrowed(input));
    }
    let kind = BASIC_OCSP.to_der().map_err(|_| invalid())?;
    let encoded = basic.to_der().map_err(|_| invalid())?;
    let bytes = OctetStringRef::new(&encoded)
        .and_then(|value| value.to_der())
        .map_err(|_| invalid())?;
    let fields = [kind, bytes].concat();
    let response_bytes = AnyRef::new(Tag::Sequence, &fields)
        .and_then(|value| value.to_der())
        .map_err(|_| invalid())?;
    let wrapped = AnyRef::new(context(TagNumber::N0, true), &response_bytes)
        .and_then(|value| value.to_der())
        .map_err(|_| invalid())?;
    let response = [b"\x0a\x01\x00".as_slice(), &wrapped].concat();
    let packet = AnyRef::new(Tag::Sequence, &response)
        .and_then(|value| value.to_der())
        .map_err(|_| invalid())?;
    Ok(packet.into())
}

fn extensions(value: AnyRef<'_>) -> Result<Option<String>, String> {
    let sequence: AnyRef<'_> = one(value, context(TagNumber::N1, true))?;
    let mut input = reader(sequence, Tag::Sequence)?;
    let mut seen = BTreeSet::new();
    let mut response_nonce = None;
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
                response_nonce = Some(opc_signature_certificate::hex(nonce.as_bytes()));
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
            _ if extension.critical => {
                return Err(format!(
                    "SIGNATURE_UNSUPPORTED_OCSP: critical extension {}",
                    extension.oid
                ));
            }
            _ => {}
        }
    }
    Ok(response_nonce)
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
    fields
        .finish((
            Status::Revoked,
            Some(revoked_at),
            reason.map(|reason| reason as u32),
        ))
        .map_err(|_| invalid())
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
    if name.as_bytes().len() != algorithm.byte_length()
        || key.as_bytes().len() != algorithm.byte_length()
        || serial.as_bytes().is_empty()
        || serial.as_bytes().len() > 20
    {
        return Err(invalid());
    }
    let (status, revoked_at, revocation_reason) = cert_status(decode(&mut fields)?)?;
    let this_update = time(decode(&mut fields)?);
    let next_update = optional(&mut fields, context(TagNumber::N0, true))?
        .map(|value| one::<GeneralizedTime>(value, context(TagNumber::N0, true)).map(time))
        .transpose()?;
    if this_update > produced_at
        || next_update.is_some_and(|next| next < this_update || next < produced_at)
        || revoked_at.is_some_and(|revoked| revoked > this_update)
    {
        return Err(invalid());
    }
    if let Some(value) = optional(&mut fields, context(TagNumber::N1, true))? {
        if extensions(value)?.is_some() {
            return Err(invalid());
        }
    }
    fields
        .finish(OcspStatus {
            algorithm: algorithm.name(),
            issuer_name_hash: opc_signature_certificate::hex(name.as_bytes()),
            issuer_key_hash: opc_signature_certificate::hex(key.as_bytes()),
            serial_number: opc_signature_certificate::hex(serial.as_bytes()),
            status,
            this_update,
            next_update,
            revoked_at,
            revocation_reason,
        })
        .map_err(|_| invalid())
}

/// Extract signed response material. This function does not make a trust
/// decision, even when a response contains an explicit certificate status.
pub fn inspect(input: &[u8], budget: usize) -> Result<OcspMaterial, String> {
    if input.is_empty()
        || input.len() > RESPONSE_BYTE_LIMIT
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
        if !seen.insert((
            entry.algorithm,
            entry.issuer_name_hash.clone(),
            entry.issuer_key_hash.clone(),
            entry.serial_number.clone(),
        )) {
            return Err(invalid());
        }
        statuses.push(entry);
    }
    if statuses.is_empty() {
        return Err(invalid());
    }
    let nonce = optional(&mut response, context(TagNumber::N1, true))?
        .map(extensions)
        .transpose()?
        .flatten();
    response.finish(()).map_err(|_| invalid())?;

    let signature_algorithm: AlgorithmIdentifierRef<'_> = decode(&mut basic)?;
    let parameters = signature_algorithm
        .parameters
        .map(|value| value.to_der())
        .transpose()
        .map_err(|_| invalid())?;
    let algorithm = opc_signature_certificate::certificate_verification_algorithm(
        &signature_algorithm.oid.to_string(),
        parameters.as_deref(),
    )?;
    let signature: BitStringRef<'_> = decode(&mut basic)?;
    let signature = signature
        .as_bytes()
        .filter(|bytes| !bytes.is_empty() && bytes.len() <= 16 * 1024)
        .ok_or_else(invalid)?;
    let mut certificates = Vec::new();
    if let Some(values) = optional(&mut basic, context(TagNumber::N0, true))? {
        let values: AnyRef<'_> = one(values, context(TagNumber::N0, true))?;
        let mut set = reader(values, Tag::Sequence)?;
        while !set.is_finished() {
            if certificates.len() >= 16 {
                return Err("SIGNATURE_OCSP_BUDGET: too many responder certificates".into());
            }
            certificates.push(opc_signature_certificate::parse_certificate(
                set.tlv_bytes().map_err(|_| invalid())?,
            )?);
        }
    }
    basic.finish(()).map_err(|_| invalid())?;
    Ok(OcspMaterial {
        info: OcspMetadata {
            responder_name_id,
            responder_key_hash,
            produced_at,
            nonce,
            algorithm,
            statuses,
        },
        tbs: tbs.to_vec(),
        signature: signature.to_vec(),
        certificates,
    })
}

#[cfg(test)]
mod tests {
    use super::{OcspQuery, Status, WireRequest, inner_response, inspect, request};
    use crate::opc_signature_certificate;
    use der::asn1::OctetStringRef;
    use der::{Decode, Encode};

    const GOOD: &[u8] = include_bytes!("../../tests/fixtures/office-signatures/good.ocsp");
    const REVOKED: &[u8] = include_bytes!("../../tests/fixtures/office-signatures/revoked.ocsp");
    const ISSUER: &[u8] = include_bytes!("../../tests/fixtures/office-signatures/root.der");
    const CHILD: &[u8] = include_bytes!("../../tests/fixtures/office-signatures/tsa.der");

    #[test]
    fn request_uses_the_validated_certificate_identity_and_one_encoded_nonce() {
        let nonce = "ab".repeat(32);
        let identity = OcspQuery {
            issuer_name_hash: "12".repeat(20),
            issuer_key_hash: "34".repeat(20),
            serial_number: "80".into(),
            nonce,
        };
        let bytes = request(&identity).expect("bounded certificate fields and nonce encode");
        let wire = WireRequest::from_der(&bytes).expect("generated request is DER");
        assert_eq!(wire.data.requests.len(), 1);
        let query = &wire.data.requests[0].certificate;
        assert_eq!(query.serial_number.as_bytes(), [0x80]);
        assert_eq!(query.issuer_name_hash.as_bytes(), [0x12; 20]);
        assert_eq!(query.issuer_key_hash.as_bytes(), [0x34; 20]);
        assert_eq!(wire.data.extensions.len(), 1);
        let extension = &wire.data.extensions[0];
        let nonce = OctetStringRef::from_der(extension.value.as_bytes())
            .expect("nonce's nested OCTET STRING");
        assert_eq!(nonce.as_bytes(), [0xab; 32]);
        let mut invalid = identity;
        invalid.serial_number = "0080".into();
        assert!(
            request(&invalid).is_err(),
            "alternate serial encodings cannot produce a separate request identity"
        );
    }

    #[test]
    fn openssl_responses_bind_name_key_and_serial_to_the_actual_issuer() {
        let issuer =
            opc_signature_certificate::parse_certificate(ISSUER).expect("issuer fixture opens");
        let child =
            opc_signature_certificate::parse_certificate(CHILD).expect("child fixture opens");
        let issuer_identity = issuer
            .ocsp_identity
            .as_ref()
            .expect("issuer has key digest facts");
        let child_identity = child
            .ocsp_identity
            .as_ref()
            .expect("child has name digest facts");
        let good = inspect(GOOD, 4_000_000).expect("valid by-key response");
        assert_eq!(
            good.info.responder_key_hash.as_ref(),
            issuer_identity.public_keys.first()
        );
        let status = &good.info.statuses[0];
        assert_eq!(status.serial_number, "02");
        assert_eq!(status.issuer_name_hash, child_identity.issuer_names[0]);
        assert_eq!(status.issuer_key_hash, issuer_identity.public_keys[0]);
        assert!(
            matches!(status.status, Status::Good),
            "the independently signed fixture is good"
        );
        assert!(
            status.next_update > Some(status.this_update),
            "the good interval is bounded"
        );
        assert_eq!(good.signature.len(), 256, "fixture signature uses RSA-2048");

        let revoked = inspect(REVOKED, 4_000_000).expect("valid by-name response");
        assert!(
            revoked.info.responder_name_id.is_some(),
            "by-name identity survives decoding"
        );
        let status = &revoked.info.statuses[0];
        assert!(
            matches!(status.status, Status::Revoked),
            "revoked is independent of response-level success"
        );
        assert_eq!(status.revocation_reason, Some(1));
        assert!(
            status.revoked_at.is_some(),
            "revocation keeps its signed effective time"
        );

        let basic = inner_response(REVOKED)
            .expect("unwrap response")
            .to_der()
            .expect("RFC DER BasicOCSPResponse");
        assert!(
            inspect(&basic, 4_000_000).is_ok(),
            "bare BasicOCSPResponse is also importable from XAdES"
        );
        assert!(
            inspect(GOOD, 4096).is_err(),
            "insufficient work budget rejects before scanning response rows"
        );
        assert!(
            inspect(&GOOD[..GOOD.len() - 1], 4_000_000).is_err(),
            "truncated DER cannot become evidence"
        );
    }
}
