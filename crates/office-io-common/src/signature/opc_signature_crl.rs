//! X.509 CRL verification material, per RFC 5280 sections 5 and 6.3.
//!
//! ONLYOFFICE's Certificate_openssl.h supplies the certificate path entry
//! point. The browser verifies this material with the path issuer's key.
use std::collections::{BTreeMap, BTreeSet};

use der::asn1::GeneralizedTime;
use der::asn1::{AnyRef, BitStringRef, OctetStringRef, UintRef};
use der::{Decode, Encode, Reader, Sequence, SliceReader, Tag, TagNumber, Tagged};
use pkcs8::AlgorithmIdentifierRef;
use serde::Serialize;
use x509_cert::ext::pkix::crl::IssuingDistributionPoint;
use x509_cert::ext::pkix::name::GeneralName;
use x509_cert::ext::pkix::{AuthorityKeyIdentifier, CrlReason};
use x509_cert::name::Name;
use x509_cert::time::Time;

use crate::opc_signature;
use crate::opc_signature_certificate;
use crate::opc_signature_certificate::{CertificateSignatureAlgorithm, DigestAlgorithm};
use crate::opc_signature_crl_scope;

pub const CRL_BYTE_LIMIT: usize = 4 * 1024 * 1024;
pub const CRL_FILE_BYTE_LIMIT: usize = 6 * 1024 * 1024;
pub const CRL_COUNT_LIMIT: usize = 16;
const ENTRY_LIMIT: usize = 100_000;
const MATCH_LIMIT: usize = 2048;
const SERIAL_QUERY_LIMIT: usize = 1152;

#[derive(Sequence)]
struct RawCrl<'a> {
    tbs: AnyRef<'a>,
    algorithm: AlgorithmIdentifierRef<'a>,
    signature: BitStringRef<'a>,
}
#[derive(Sequence)]
struct Extension<'a> {
    oid: der::asn1::ObjectIdentifier,
    #[asn1(default = "Default::default")]
    critical: bool,
    value: OctetStringRef<'a>,
}
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct RevokedCertificate {
    pub serial_number: String,
    pub revoked_at: u64,
    pub invalidity_date: Option<u64>,
    pub reason: u32,
    pub issuer_names: Vec<String>,
}
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct CrlMetadata {
    pub issuer: String,
    pub issuer_name_id: String,
    pub this_update: u64,
    pub next_update: Option<u64>,
    pub algorithm: Option<CertificateSignatureAlgorithm>,
    pub authority_key_id: Option<String>,
    pub authority_serial: Option<String>,
    pub authority_issuers: Vec<String>,
    pub number: Option<String>,
    pub delta_base: Option<String>,
    pub only_user_certificates: bool,
    pub only_ca_certificates: bool,
    pub indirect: bool,
    pub scope_names: Vec<String>,
    pub issuing_point_digest: Option<String>,
    pub reasons: u16,
    pub unsupported_constraints: Vec<String>,
    pub entries_scanned: usize,
    pub revoked: Vec<RevokedCertificate>,
}
#[non_exhaustive]
pub struct CrlMaterial {
    pub metadata: CrlMetadata,
    pub tbs: Vec<u8>,
    pub issuer_name: Vec<u8>,
    pub signature: Vec<u8>,
    pub ecdsa_signatures: Vec<(usize, Vec<u8>)>,
}

/// Decodes one complete PEM CRL, or borrows DER input directly.
pub fn decode_file(input: &[u8]) -> Result<std::borrow::Cow<'_, [u8]>, String> {
    use std::borrow::Cow;
    if input.first() == Some(&0x30) {
        return Ok(Cow::Borrowed(input));
    }
    let text = std::str::from_utf8(input).map_err(|_| invalid())?.trim();
    let body = text
        .strip_prefix("-----BEGIN X509 CRL-----")
        .and_then(|text| text.strip_suffix("-----END X509 CRL-----"))
        .ok_or_else(invalid)?;
    opc_signature::decode_base64(body, CRL_BYTE_LIMIT).map(Cow::Owned)
}
fn invalid() -> String {
    "SIGNATURE_INVALID_CRL: malformed or inconsistent revocation list".into()
}
fn reader(value: AnyRef<'_>) -> Result<SliceReader<'_>, String> {
    if value.tag() != Tag::Sequence {
        return Err(invalid());
    }
    SliceReader::new(value.value()).map_err(|_| invalid())
}
fn extensions(value: AnyRef<'_>) -> Result<Vec<Extension<'_>>, String> {
    let mut input = reader(value)?;
    let mut output = Vec::new();
    let mut seen = BTreeSet::new();
    while !input.is_finished() {
        let extension: Extension<'_> = input.decode().map_err(|_| invalid())?;
        if output.len() >= 32 || !seen.insert(extension.oid) {
            return Err(invalid());
        }
        output.push(extension);
    }
    Ok(output)
}
fn number(value: &[u8]) -> Result<String, String> {
    let value = UintRef::from_der(value).map_err(|_| invalid())?;
    if value.as_bytes().len() > 20 {
        return Err(invalid());
    }
    Ok(opc_signature_certificate::hex(value.as_bytes()))
}

fn requested_serials(serials: &[String]) -> Result<BTreeSet<Vec<u8>>, String> {
    let mut requested = BTreeSet::new();
    for serial in serials {
        if serial.len() % 2 != 0 || !(2..=40).contains(&serial.len()) {
            return Err(invalid());
        }
        let mut bytes = Vec::with_capacity(serial.len() / 2);
        for pair in serial.as_bytes().chunks_exact(2) {
            let digit = |byte| match byte {
                b'0'..=b'9' => Ok(byte - b'0'),
                b'a'..=b'f' => Ok(byte - b'a' + 10),
                _ => Err(invalid()),
            };
            bytes.push((digit(pair[0])? << 4) | digit(pair[1])?);
        }
        let start = bytes
            .iter()
            .position(|&byte| byte != 0)
            .unwrap_or(bytes.len() - 1);
        requested.insert(bytes[start..].to_vec());
    }
    Ok(requested)
}

/// Parses DER v1/v2 CRLs with a bounded serial query. No verification success is
/// inferred from this parser: dates, issuer, key usage and signature are checked
/// against the actual certificate path in the Worker before applying results.
pub fn inspect(
    input: &[u8],
    serials: &[String],
    working_budget: usize,
) -> Result<CrlMaterial, String> {
    if input.is_empty()
        || input.len() > CRL_BYTE_LIMIT
        || serials.len() > SERIAL_QUERY_LIMIT
        || input.len().saturating_mul(32).saturating_add(65536) > working_budget
    {
        return Err("SIGNATURE_CRL_BUDGET: revocation list exceeds its budget".into());
    }
    let requested = requested_serials(serials)?;
    let raw = RawCrl::from_der(input).map_err(|_| invalid())?;
    let mut tbs = reader(raw.tbs)?;
    let version = if tbs.peek_tag().map_err(|_| invalid())? == Tag::Integer {
        Some(tbs.decode::<u32>().map_err(|_| invalid())?)
    } else {
        None
    };
    if version.is_some_and(|value| value != 1) {
        return Err(invalid());
    }
    let algorithm: AlgorithmIdentifierRef<'_> = tbs.decode().map_err(|_| invalid())?;
    if algorithm != raw.algorithm {
        return Err(invalid());
    }
    let issuer: Name = tbs.decode().map_err(|_| invalid())?;
    let issuer_name = issuer.to_der().map_err(|_| invalid())?;
    let this_update: Time = tbs.decode().map_err(|_| invalid())?;
    let next_update: Option<Time> = if !tbs.is_finished()
        && matches!(
            tbs.peek_tag().map_err(|_| invalid())?,
            Tag::UtcTime | Tag::GeneralizedTime
        ) {
        Some(tbs.decode().map_err(|_| invalid())?)
    } else {
        None
    };
    let this_update = this_update.to_unix_duration().as_secs();
    let next_update = next_update.map(|value| value.to_unix_duration().as_secs());
    if next_update.is_some_and(|value| value < this_update) {
        return Err(invalid());
    }
    let entries: Option<AnyRef<'_>> =
        if !tbs.is_finished() && tbs.peek_tag().map_err(|_| invalid())? == Tag::Sequence {
            Some(tbs.decode().map_err(|_| invalid())?)
        } else {
            None
        };
    let ext = if tbs.is_finished() {
        None
    } else {
        let wrapper: AnyRef<'_> = tbs.decode().map_err(|_| invalid())?;
        let expected = Tag::ContextSpecific {
            constructed: true,
            number: TagNumber::N0,
        };
        if wrapper.tag() != expected {
            return Err(invalid());
        }
        Some(AnyRef::from_der(wrapper.value()).map_err(|_| invalid())?)
    };
    tbs.finish(()).map_err(|_| invalid())?;
    if ext.is_some() && version.is_none() {
        return Err(invalid());
    }
    let parameters = algorithm
        .parameters
        .map(|value| value.to_der())
        .transpose()
        .map_err(|_| invalid())?;
    let mut metadata = CrlMetadata {
        issuer: issuer.to_string(),
        issuer_name_id: opc_signature_crl_scope::name_id(&issuer_name),
        this_update,
        next_update,
        algorithm: opc_signature_certificate::certificate_verification_algorithm(
            &algorithm.oid.to_string(),
            parameters.as_deref(),
        )?,
        authority_key_id: None,
        authority_serial: None,
        authority_issuers: Vec::new(),
        number: None,
        delta_base: None,
        only_user_certificates: false,
        only_ca_certificates: false,
        indirect: false,
        scope_names: Vec::new(),
        issuing_point_digest: None,
        reasons: opc_signature_crl_scope::ALL_REASONS,
        unsupported_constraints: Vec::new(),
        entries_scanned: 0,
        revoked: Vec::new(),
    };
    if let Some(ext) = ext {
        for extension in extensions(ext)? {
            let oid = extension.oid.to_string();
            let bytes = extension.value.as_bytes();
            match oid.as_str() {
                "2.5.29.35" => {
                    let value = AuthorityKeyIdentifier::from_der(bytes).map_err(|_| invalid())?;
                    if value
                        .key_identifier
                        .as_ref()
                        .is_some_and(|id| id.as_bytes().is_empty() || id.as_bytes().len() > 128)
                    {
                        return Err(invalid());
                    }
                    metadata.authority_key_id = value
                        .key_identifier
                        .map(|value| opc_signature_certificate::hex(value.as_bytes()));
                    match (
                        value.authority_cert_issuer,
                        value.authority_cert_serial_number,
                    ) {
                        (Some(issuers), Some(serial)) => {
                            metadata.authority_serial =
                                Some(opc_signature_certificate::hex(serial.as_bytes()));
                            metadata.authority_issuers =
                                opc_signature_crl_scope::issuer_ids(&issuers)
                                    .map_err(|_| invalid())?;
                        }
                        (None, None) => {}
                        _ => return Err(invalid()),
                    }
                }
                "2.5.29.20" => metadata.number = Some(number(bytes)?),
                "2.5.29.27" => metadata.delta_base = Some(number(bytes)?),
                "2.5.29.28" => {
                    // x509-cert 0.2.5 associates this type with the wrong OID;
                    // dispatch by the actual CRL extension OID, then decode it.
                    let point = IssuingDistributionPoint::from_der(bytes).map_err(|_| invalid())?;
                    if u8::from(point.only_contains_user_certs)
                        + u8::from(point.only_contains_ca_certs)
                        + u8::from(point.only_contains_attribute_certs)
                        > 1
                    {
                        return Err(invalid());
                    }
                    metadata.only_user_certificates = point.only_contains_user_certs;
                    metadata.only_ca_certificates = point.only_contains_ca_certs;
                    metadata.indirect = point.indirect_crl;
                    metadata.scope_names = opc_signature_crl_scope::normalized_names(
                        point.distribution_point,
                        &issuer,
                    )
                    .map_err(|_| invalid())?;
                    metadata.issuing_point_digest = Some(opc_signature_certificate::hex(
                        &DigestAlgorithm::Sha256.digest(bytes),
                    ));
                    metadata.reasons = opc_signature_crl_scope::reasons(point.only_some_reasons)
                        .ok_or_else(invalid)?;
                    if point.only_contains_attribute_certs {
                        metadata.unsupported_constraints.push(oid);
                    }
                }
                _ if extension.critical => metadata.unsupported_constraints.push(oid),
                _ => {}
            }
        }
    }
    let mut unsupported_entry_extensions = BTreeSet::new();
    if let Some(entries) = entries {
        let mut input = reader(entries)?;
        let mut issuer_indexes = BTreeMap::from([(metadata.issuer_name_id.clone(), 0)]);
        let mut entry_issuers = vec![metadata.issuer_name_id.clone()];
        let mut seen = BTreeSet::new();
        while !input.is_finished() {
            metadata.entries_scanned += 1;
            if metadata.entries_scanned > ENTRY_LIMIT {
                return Err("SIGNATURE_CRL_BUDGET: too many revoked certificates".into());
            }
            let row: AnyRef<'_> = input.decode().map_err(|_| invalid())?;
            let mut row = reader(row)?;
            let serial: UintRef<'_> = row.decode().map_err(|_| invalid())?;
            let serial = serial.as_bytes();
            if serial.len() > 20 {
                return Err(invalid());
            }
            let revoked: Time = row.decode().map_err(|_| invalid())?;
            let mut reason = 0;
            let mut invalidity_date = None;
            if !row.is_finished() {
                if version.is_none() {
                    return Err(invalid());
                }
                let value = row.decode().map_err(|_| invalid())?;
                for extension in extensions(value)? {
                    let oid = extension.oid.to_string();
                    if oid == "2.5.29.21" {
                        reason = CrlReason::from_der(extension.value.as_bytes())
                            .map_err(|_| invalid())? as u32;
                    } else if oid == "2.5.29.24" {
                        invalidity_date = Some(
                            GeneralizedTime::from_der(extension.value.as_bytes())
                                .map_err(|_| invalid())?
                                .to_unix_duration()
                                .as_secs(),
                        );
                    } else if oid == "2.5.29.29" {
                        if !metadata.indirect || !extension.critical {
                            return Err(invalid());
                        }
                        let names = Vec::<GeneralName>::from_der(extension.value.as_bytes())
                            .map_err(|_| invalid())?;
                        entry_issuers =
                            opc_signature_crl_scope::issuer_ids(&names).map_err(|_| invalid())?;
                    } else if extension.critical {
                        unsupported_entry_extensions.insert(oid);
                        if unsupported_entry_extensions.len() > 32 {
                            return Err(invalid());
                        }
                    }
                }
            }
            row.finish(()).map_err(|_| invalid())?;
            if reason == 8 && metadata.delta_base.is_none() {
                return Err(invalid());
            }
            for issuer in &entry_issuers {
                let count = issuer_indexes.len();
                if count >= 32 && !issuer_indexes.contains_key(issuer) {
                    return Err("SIGNATURE_CRL_BUDGET: too many certificate issuers".into());
                }
                let index = if let Some(&index) = issuer_indexes.get(issuer) {
                    index
                } else {
                    issuer_indexes.insert(issuer.clone(), count);
                    count
                };
                if seen.len() >= ENTRY_LIMIT * 4 || !seen.insert((index, serial)) {
                    return Err(invalid());
                }
            }
            if requested.contains(serial) {
                if metadata.revoked.len() >= MATCH_LIMIT {
                    return Err("SIGNATURE_CRL_BUDGET: too many matching revocation entries".into());
                }
                metadata.revoked.push(RevokedCertificate {
                    serial_number: opc_signature_certificate::hex(serial),
                    revoked_at: revoked.to_unix_duration().as_secs(),
                    invalidity_date,
                    reason,
                    issuer_names: if metadata.indirect {
                        entry_issuers.clone()
                    } else {
                        Vec::new()
                    },
                });
            }
        }
    }
    metadata
        .unsupported_constraints
        .extend(unsupported_entry_extensions);
    metadata.unsupported_constraints.sort();
    metadata.unsupported_constraints.dedup();
    let signature = raw.signature.as_bytes().ok_or_else(invalid)?.to_vec();
    let mut ecdsa_signatures = Vec::new();
    if algorithm.oid.to_string().starts_with("1.2.840.10045.4.") {
        for size in [32, 48, 66] {
            if let Ok(bytes) = opc_signature_certificate::ecdsa_der_to_raw(&signature, size) {
                ecdsa_signatures.push((size, bytes));
            }
        }
        if ecdsa_signatures.is_empty() {
            return Err(invalid());
        }
    }
    Ok(CrlMaterial {
        metadata,
        tbs: raw.tbs.to_der().map_err(|_| invalid())?,
        issuer_name,
        signature,
        ecdsa_signatures,
    })
}

#[cfg(test)]
mod tests {
    use std::borrow::Cow;

    use base64::prelude::{BASE64_STANDARD, Engine};

    use super::{decode_file, inspect};

    // OpenSSL fixture from an isolated test CA. Only public data is retained.
    const REVOKED: &[u8] = include_bytes!("../../tests/fixtures/office-signatures/revoked.der");
    const ROOT: &[u8] = include_bytes!("../../tests/fixtures/office-signatures/root.der");

    #[test]
    fn public_crl_fixture_returns_only_requested_revocations() {
        let list = inspect(REVOKED, &["0002".into(), "03".into()], 1_000_000)
            .expect("OpenSSL CRL should decode and match its revoked serial");
        assert_eq!(list.metadata.number.as_deref(), Some("01"));
        assert_eq!(list.metadata.entries_scanned, 1);
        assert_eq!(list.metadata.revoked.len(), 1);
        assert_eq!(list.metadata.revoked[0].serial_number, "02");
        assert_eq!(list.metadata.revoked[0].reason, 1);
        assert!(
            list.metadata.authority_key_id.is_some(),
            "fixture records its issuer key identifier"
        );
        assert!(
            list.metadata.next_update > Some(list.metadata.this_update),
            "fixture has a bounded validity interval"
        );
        assert_eq!(list.signature.len(), 256, "fixture uses RSA-2048");
        let issuer = crate::opc_signature_certificate::parse_certificate(ROOT)
            .expect("fixture CA certificate");
        assert!(
            issuer.crl_signing_allowed,
            "the fixture issuer is authorized for CRL signatures"
        );
        assert_eq!(
            list.issuer_name, issuer.subject_der,
            "the CRL identifies its actual issuer"
        );
        assert!(
            inspect(REVOKED, &[], 1024).is_err(),
            "work is budgeted before scanning rows"
        );
        assert!(
            matches!(decode_file(REVOKED), Ok(Cow::Borrowed(_))),
            "DER ingress is borrowed"
        );

        let pem = format!(
            "-----BEGIN X509 CRL-----\n{}\n-----END X509 CRL-----\n",
            BASE64_STANDARD.encode(REVOKED)
        );
        assert_eq!(
            decode_file(pem.as_bytes())
                .expect("PEM should decode")
                .as_ref(),
            REVOKED
        );
    }
}
